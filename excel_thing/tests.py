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

from .models import (
    DemandRecord,
    Inventory,
    LegacyInventory,
    WipAssociation,
    WipDemandRecord,
    WipRequirement,
)
from .utils import (
    build_wip_association_index,
    normalize_part_key,
    normalize_wip_key,
    wips_for_fg,
)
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


def work_center_upload(rows, filename="items-demand-per-work-center.xlsx"):
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Demmand report info"
    summary.append([])
    summary.append([])
    summary.append([])
    summary.append(["CL", "Item Number", "2026-02-03", "On Hand", "Work Center"])

    worksheet = workbook.create_sheet("Sheet1")
    worksheet.append([])
    worksheet.append([])
    worksheet.append([])
    worksheet.append(
        [
            "CL",
            "FG",
            "Item Number",
            "2026-02-03",
            "2026-02-04",
            "On Hand",
            "Work Center",
            "Comments",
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
        self.association = WipAssociation.objects.create(fg="old-fg", wip="WOLD")
        self.requirement = WipRequirement.objects.create(
            wip="WOLD", required_quantity=10
        )
        self.wip_demand = WipDemandRecord.objects.create(
            wip="WOLD",
            calendar_day=date(2026, 1, 2),
            work_center="OLD",
            quantity=10,
        )

    @patch("excel_thing.views.render")
    def test_dashboard_view_provides_current_data_for_display(self, render_mock):
        request = RequestFactory().get(reverse("index"))

        index_view(request)

        context = render_mock.call_args.args[2]
        self.assertEqual(list(context["demand_records"]), [self.demand])
        self.assertEqual(context["inventory_rows"], [])
        self.assertEqual(context["inventory_wip_count"], 0)
        self.assertTrue(context["associations_loaded"])
        self.assertTrue(context["requirements_loaded"])
        self.assertNotEqual(context["asset_version"], "")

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
                "wip",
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
        self.assertIn("Calendar Availability", content)
        self.assertNotIn("Grouped by Work Center", content)
        self.assertNotIn("Group by Work Center", content)
        self.assertIn('id="calendarLookupInput"', content)
        self.assertIn('id="calendarLookupDate"', content)
        self.assertNotIn('id="calendarLookupFrom"', content)
        self.assertNotIn('id="calendarLookupTo"', content)
        self.assertIn('id="calendarLookupButton"', content)
        self.assertIn("Item Number (WIP)", content)
        self.assertIn("Associated FG", content)
        self.assertIn('class="quantity-header">Standard Cost</th>', content)
        self.assertIn('class="quantity-header">OnHand</th>', content)
        self.assertIn('class="quantity-header">Needs to Ship</th>', content)
        self.assertIn("Work Center(s)", content)
        self.assertNotIn("Net Demand", content)
        self.assertNotIn("Difference", content)
        self.assertNotIn('id="groupedWrap"', content)
        self.assertNotIn('id="groupedBody"', content)
        self.assertNotIn("Finished Good &rarr; WIP lookup", content)
        self.assertNotIn('id="wipLookupInput"', content)
        self.assertNotIn('id="wipLookupButton"', content)
        self.assertIn('{{ item.standard_cost|floatformat:2 }}', content)
        self.assertNotIn('<th scope="col">Class</th>', content)
        self.assertNotIn('<th scope="col">Rev</th>', content)
        self.assertNotIn('<th scope="col">Non Conform</th>', content)
        self.assertIn("inventory-note", content)
        self.assertIn("WIP inventory rows", content)
        js_path = (
            Path(__file__).parent / "static" / "excel_thing" / "js" / "auto_upload.js"
        )
        self.assertNotIn("controlsPanel", js_path.read_text())
        self.assertNotIn("renderGrouped", js_path.read_text())
        self.assertNotIn("calendarLookupFrom", js_path.read_text())
        self.assertNotIn("calendarLookupTo", js_path.read_text())
        self.assertIn("?v={{ asset_version }}", content)
        self.assertIn("Items Demand per Work Center", content)
        self.assertIn("<th scope=\"col\">WIP</th>", content)
        material_pos = content.index("<th scope=\"col\">Material Number</th>")
        wip_pos = content.index("<th scope=\"col\">WIP</th>", material_pos)
        next_header_pos = content.index("<th scope=\"col\">Description</th>", wip_pos)
        self.assertLess(material_pos, wip_pos)
        self.assertLess(wip_pos, next_header_pos)

    def test_hidden_elements_are_forced_hidden_by_css(self):
        css_path = (
            Path(__file__).parent / "static" / "excel_thing" / "css" / "styles.css"
        )

        self.assertIn("[hidden]", css_path.read_text())
        self.assertIn("display: none !important", css_path.read_text())

    def test_zss_demand_upload_replaces_demand_and_clears_wip_data(self):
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
        self.assertFalse(
            WipAssociation.objects.filter(pk=self.association.pk).exists()
        )
        self.assertFalse(
            WipRequirement.objects.filter(pk=self.requirement.pk).exists()
        )
        self.assertFalse(
            WipDemandRecord.objects.filter(pk=self.wip_demand.pk).exists()
        )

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
        self.assertTrue(
            WipAssociation.objects.filter(pk=self.association.pk).exists()
        )
        self.assertTrue(
            WipRequirement.objects.filter(pk=self.requirement.pk).exists()
        )
        self.assertTrue(
            WipDemandRecord.objects.filter(pk=self.wip_demand.pk).exists()
        )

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

    def test_real_zss_demand_workbook_imports(self):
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

    def test_real_work_center_demand_workbook_imports(self):
        upload = sample_workbook_upload(
            "Items Demand per work center (1).xlsx",
            "demand_center_file",
        )

        response = self.client.post(
            reverse("upload_demand"), {"demand_center_file": upload}
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertGreater(DemandRecord.objects.count(), 1000)
        self.assertLess(DemandRecord.objects.count(), 30000)
        self.assertFalse(
            DemandRecord.objects.filter(material__startswith="W").exists()
        )
        self.assertTrue(DemandRecord.objects.filter(material="1038047001").exists())
        self.assertEqual(
            set(DemandRecord.objects.values_list("record_type", flat=True)),
            {"Actual Requirements", "On-Hand Stock"},
        )
        self.assertIn(
            "FAB", set(DemandRecord.objects.values_list("work_center", flat=True))
        )
        self.assertEqual(WipAssociation.objects.count(), 146)
        self.assertEqual(
            WipAssociation.objects.values("fg").distinct().count(), 111
        )
        self.assertEqual(
            WipAssociation.objects.values("wip").distinct().count(), 68
        )
        self.assertEqual(WipRequirement.objects.count(), 5772)
        self.assertEqual(
            WipRequirement.objects.get(wip="W1026315001").required_quantity,
            Decimal("2923"),
        )
        self.assertGreater(WipDemandRecord.objects.count(), 1000)
        self.assertEqual(
            sum(
                record.quantity
                for record in WipDemandRecord.objects.filter(wip="W1026315001")
            ),
            Decimal("2923"),
        )
        self.assertGreater(
            WipDemandRecord.objects.filter(wip="W1026315001").count(), 1
        )

        lookup = self.client.get(
            reverse("wip_lookup"),
            {
                "fg": (
                    "1065748001,24685301,1069098001,442B7601,"
                    "894546209-6205,SPL34908D01,06369,1038047001,10380470011"
                )
            },
        )
        payload = lookup.json()
        self.assertTrue(payload["associations_loaded"])
        self.assertTrue(payload["requirements_loaded"])
        self.assertTrue(payload["inventory_loaded"])
        by_fg = {item["fg"]: item["wips"] for item in payload["results"]}
        wip_names = lambda item: [detail["wip"] for detail in item]
        self.assertEqual(wip_names(by_fg["1065748001"]), ["W1058479001"])
        self.assertEqual(
            wip_names(by_fg["24685301"]),
            ["W24685601", "W24685701", "W24685702"],
        )
        self.assertEqual(
            wip_names(by_fg["1069098001"]), ["W1044301001", "W237858001"]
        )
        self.assertEqual(wip_names(by_fg["442B7601"]), ["W442B7701"])
        self.assertEqual(wip_names(by_fg["894546209-6205"]), ["W900746200"])
        self.assertEqual(
            wip_names(by_fg["SPL34908D01"]),
            [
                "W237852005",
                "W237852005-22IFD",
                "W237852006",
                "W237852006-22IFD",
                "W237853005-22IFD",
                "W237853006-22IFD",
            ],
        )
        self.assertEqual(wip_names(by_fg["06369"]), [])
        self.assertEqual(
            wip_names(by_fg["1038047001"]),
            ["W1026314001", "W1026315001"],
        )
        self.assertEqual(
            wip_names(by_fg["10380470011"]),
            ["W1026314001", "W1026315001"],
        )
        detail = next(
            item
            for item in by_fg["1038047001"]
            if item["wip"] == "W1026315001"
        )
        self.assertEqual(Decimal(detail["requirement"]), Decimal("2923"))
        self.assertEqual(Decimal(detail["on_hand"]), Decimal("0"))
        self.assertEqual(detail["status"], "Make more")
        self.assertEqual(Decimal(detail["shortfall"]), Decimal("2923"))

    def test_wip_lookup_uses_real_inventory_for_associated_wips(self):
        demand_upload = sample_workbook_upload(
            "Items Demand per work center (1).xlsx",
            "demand_center_file",
        )
        inventory_upload = sample_workbook_upload(
            "InventoryLevel.xlsx", "excel_file"
        )

        self.client.post(
            reverse("upload_demand"), {"demand_center_file": demand_upload}
        )
        self.client.post(
            reverse("upload_inventory"), {"excel_file": inventory_upload}
        )

        response = self.client.get(
            reverse("wip_lookup"), {"fg": "1038047001,10380470011"}
        )
        payload = response.json()
        by_fg = {item["fg"]: item["wips"] for item in payload["results"]}
        for fg in ("1038047001", "10380470011"):
            detail = next(
                item
                for item in by_fg[fg]
                if item["wip"] == "W1026315001"
            )
            self.assertEqual(Decimal(detail["requirement"]), Decimal("2923"))
            self.assertEqual(Decimal(detail["on_hand"]), Decimal("614"))
            self.assertEqual(detail["status"], "Make more")
            self.assertEqual(Decimal(detail["shortfall"]), Decimal("2309"))

    def test_inventory_table_paginates_large_imports(self):
        Inventory.objects.bulk_create(
            [
                Inventory(
                    item_class="WP",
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
        self.assertEqual(len(first_page.context["inventory_rows"]), 100)
        self.assertEqual(first_page.context["inventory_page"].paginator.count, 105)
        self.assertEqual(first_page.context["inventory_wip_count"], 105)

        second_page = self.client.get(reverse("index"), {"inventory_page": 2})
        self.assertEqual(len(second_page.context["inventory_rows"]), 5)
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


class WipLookupTests(TestCase):
    def test_normalize_part_key_handles_numeric_and_alphanumeric_parts(self):
        self.assertEqual(normalize_part_key("000541"), "541")
        self.assertEqual(normalize_part_key(541), "541")
        self.assertEqual(normalize_part_key("  spl34908d01 "), "SPL34908D01")
        self.assertEqual(normalize_part_key("442B7601"), "442B7601")
        self.assertIsNone(normalize_part_key(""))
        self.assertIsNone(normalize_part_key(None))

    def test_association_index_uses_explicit_pairs_only(self):
        index = build_wip_association_index(
            [
                ("1065748001", "W1058479001"),
                ("24685301", "W24685601"),
                ("246853011", "W24685601"),
                ("1069098001", "W1044301001"),
                ("442B7601", "W442B7701"),
                ("442B76011", "W442B7701"),
                ("894546209-6205", "W900746200"),
                ("SPL34908D01", "W237853006-22IFD"),
                ("SPL34908D01", "W237852005"),
                ("SPL34908D01", "W237852005"),
            ]
        )

        self.assertEqual(wips_for_fg("1065748001", index), ["W1058479001"])
        self.assertEqual(wips_for_fg("01065748001", index), ["W1058479001"])
        self.assertEqual(wips_for_fg("24685301", index), ["W24685601"])
        self.assertEqual(wips_for_fg("1069098001", index), ["W1044301001"])
        self.assertEqual(wips_for_fg("442b7601", index), ["W442B7701"])
        self.assertEqual(wips_for_fg("894546209-6205", index), ["W900746200"])
        self.assertEqual(
            wips_for_fg("SPL34908D01", index),
            ["W237852005", "W237853006-22IFD"],
        )
        self.assertEqual(wips_for_fg("10664", index), [])
        self.assertEqual(wips_for_fg("non-numeric", index), [])

    @patch("excel_thing.views.render")
    def test_demand_data_includes_explicit_wip_matches(self, render_mock):
        WipAssociation.objects.create(fg="442B7601", wip="W442B7701")
        DemandRecord.objects.create(
            material="442B7601",
            description="",
            unit="",
            record_type="Actual Requirements",
            work_center="A20",
            calendar_day=date(2026, 2, 3),
            quantity=1,
        )

        index_view(RequestFactory().get(reverse("index")))

        demand_data = render_mock.call_args.args[2]["demand_data"]
        self.assertEqual(demand_data[0]["wip"], ["W442B7701"])

    def test_wip_lookup_endpoint_returns_batch_results(self):
        WipAssociation.objects.create(fg="1065748001", wip="W1058479001")
        WipAssociation.objects.create(fg="442B7601", wip="W442B7701")
        WipAssociation.objects.create(fg="442B76011", wip="W442B7701")
        WipRequirement.objects.create(
            wip="W1058479001", required_quantity=10
        )
        WipRequirement.objects.create(wip="W442B7701", required_quantity=5)
        Inventory.objects.create(
            item_class="WP",
            item_number="W1058479001",
            revision="A",
            standard_cost=1,
            on_hand=3,
            non_conform=0,
        )
        Inventory.objects.create(
            item_class="WP",
            item_number="W1058479001",
            revision="B",
            standard_cost=1,
            on_hand=4,
            non_conform=0,
        )
        Inventory.objects.create(
            item_class="WP",
            item_number="w442b7701",
            revision="",
            standard_cost=1,
            on_hand=5,
            non_conform=0,
        )

        response = self.client.get(
            reverse("wip_lookup"),
            {"fg": "1065748001, 442b7601\n999999, 442B7601"},
        )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            response.json(),
            {
                "results": [
                    {
                        "fg": "1065748001",
                        "wips": [
                            {
                                "wip": "W1058479001",
                                "requirement": "10.000",
                                "on_hand": "4.00",
                                "status": "Make more",
                                "shortfall": "6.000",
                            }
                        ],
                    },
                    {
                        "fg": "442b7601",
                        "wips": [
                            {
                                "wip": "W442B7701",
                                "requirement": "5.000",
                                "on_hand": "5.00",
                                "status": "Good",
                                "shortfall": None,
                            }
                        ],
                    },
                    {"fg": "999999", "wips": []},
                ],
                "associations_loaded": True,
                "requirements_loaded": True,
                "inventory_loaded": True,
            },
        )

    def test_wip_lookup_uses_last_inventory_row_not_sum_or_highest_revision(self):
        WipAssociation.objects.create(fg="1038047001", wip="W1026315001")
        WipRequirement.objects.create(
            wip="W1026315001", required_quantity=10
        )
        Inventory.objects.create(
            item_class="WP",
            item_number="W1026315001",
            revision="B",
            standard_cost=1,
            on_hand=4,
            non_conform=0,
        )
        Inventory.objects.create(
            item_class="WP",
            item_number="W1026315001",
            revision="A",
            standard_cost=1,
            on_hand=3,
            non_conform=0,
        )

        response = self.client.get(
            reverse("wip_lookup"), {"fg": "1038047001"}
        )

        detail = response.json()["results"][0]["wips"][0]
        self.assertEqual(detail["on_hand"], "3.00")
        self.assertEqual(detail["status"], "Make more")
        self.assertEqual(detail["shortfall"], "7.000")

    def test_wip_lookup_prefers_later_blank_revision_row(self):
        WipAssociation.objects.create(fg="82437", wip="W82437C39")
        WipRequirement.objects.create(wip="W82437C39", required_quantity=5)
        Inventory.objects.create(
            item_class="WP",
            item_number="W82437C39",
            revision="A",
            standard_cost=1,
            on_hand=2,
            non_conform=0,
        )
        Inventory.objects.create(
            item_class="WP",
            item_number="W82437C39",
            revision="",
            standard_cost=1,
            on_hand=1,
            non_conform=0,
        )

        response = self.client.get(reverse("wip_lookup"), {"fg": "82437"})

        detail = response.json()["results"][0]["wips"][0]
        self.assertEqual(detail["on_hand"], "1.00")

    def test_wip_lookup_endpoint_reports_when_no_associations_are_loaded(self):
        response = self.client.get(
            reverse("wip_lookup"), {"fg": "1065748001"}
        )

        self.assertEqual(
            response.json(),
            {
                "results": [
                    {
                        "fg": "1065748001",
                        "wips": [],
                    }
                ],
                "associations_loaded": False,
                "requirements_loaded": False,
                "inventory_loaded": False,
            },
        )

    def test_wip_lookup_reports_missing_requirement_and_inventory(self):
        WipAssociation.objects.create(fg="1038047001", wip="W1026315001")

        response = self.client.get(
            reverse("wip_lookup"), {"fg": "1038047001"}
        )
        detail = response.json()["results"][0]["wips"][0]
        self.assertEqual(detail["status"], "No requirement data")
        self.assertIsNone(detail["requirement"])
        self.assertIsNone(detail["on_hand"])
        self.assertIsNone(detail["shortfall"])

        WipRequirement.objects.create(
            wip="W1026315001", required_quantity=25
        )
        response = self.client.get(
            reverse("wip_lookup"), {"fg": "1038047001"}
        )
        detail = response.json()["results"][0]["wips"][0]
        self.assertEqual(detail["status"], "Inventory not loaded")
        self.assertEqual(detail["requirement"], "25.000")
        self.assertIsNone(detail["on_hand"])

    def test_work_center_upload_imports_demand_and_explicit_associations(self):
        upload = work_center_upload(
            [
                [
                    "WP",
                    "1065748001\n1065748002",
                    "W1058479001",
                    0,
                    5,
                    7,
                    "A20",
                    "",
                ],
                [
                    "WP",
                    "1065748001",
                    "W1058479001",
                    0,
                    5,
                    9,
                    "A20",
                    "duplicate pair",
                ],
                ["FG", None, "1065748001", 100, 200, 0, "A20", ""],
                ["WP", None, "W999999", 0, 0, 0, "CUT", ""],
            ]
        )

        response = self.client.post(
            reverse("upload_demand"), {"demand_center_file": upload}
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertFalse(
            DemandRecord.objects.filter(material__startswith="W").exists()
        )
        fg_rows = DemandRecord.objects.filter(material="1065748001")
        self.assertEqual(
            {
                (row.record_type, row.calendar_day, row.quantity)
                for row in fg_rows
            },
            {
                ("Actual Requirements", date(2026, 2, 3), Decimal("100.000")),
                ("Actual Requirements", date(2026, 2, 4), Decimal("200.000")),
                ("On-Hand Stock", date(2026, 2, 3), Decimal("0.000")),
            },
        )
        self.assertEqual(
            set(WipAssociation.objects.values_list("fg", "wip")),
            {
                ("1065748001", "W1058479001"),
                ("1065748002", "W1058479001"),
            },
        )
        self.assertFalse(
            WipAssociation.objects.filter(wip="W999999").exists()
        )
        self.assertEqual(
            {
                (item.wip, item.required_quantity, item.work_center)
                for item in WipRequirement.objects.all()
            },
            {
                ("W1058479001", Decimal("10.000"), "A20"),
                ("W999999", Decimal("0.000"), "CUT"),
            },
        )

    def test_work_center_upload_replaces_existing_associations(self):
        WipAssociation.objects.create(fg="old-fg", wip="WOLD")
        WipRequirement.objects.create(wip="WOLD", required_quantity=8)
        upload = work_center_upload(
            [
                ["WP", "1065748001", "W1058479001", 1, None, 0, "A20", ""],
            ]
        )

        response = self.client.post(
            reverse("upload_demand"), {"demand_center_file": upload}
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertEqual(
            list(WipAssociation.objects.values_list("fg", "wip")),
            [("1065748001", "W1058479001")],
        )
        self.assertEqual(
            list(
                WipRequirement.objects.values_list(
                    "wip", "required_quantity"
                )
            ),
            [("W1058479001", Decimal("1.000"))],
        )

    def test_zss_upload_clears_existing_associations(self):
        WipAssociation.objects.create(fg="old-fg", wip="WOLD")
        WipRequirement.objects.create(wip="WOLD", required_quantity=8)
        upload = zss_upload(
            [["new-demand", "Part", "Piece", "Open Orders", 1, None, 1]]
        )

        response = self.client.post(
            reverse("upload_demand"), {"demand_center_file": upload}
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertEqual(WipAssociation.objects.count(), 0)
        self.assertEqual(WipRequirement.objects.count(), 0)


class CalendarLookupTests(TestCase):
    def _lookup(self, materials, as_of="2026-02-05"):
        return self.client.get(
            reverse("calendar_lookup"),
            {"materials": materials, "date": as_of},
        )

    def _inventory(
        self,
        item_number,
        *,
        item_class="WP",
        description="",
        standard_cost="1",
        on_hand=0,
    ):
        return Inventory.objects.create(
            item_class=item_class,
            item_number=item_number,
            revision="",
            description=description,
            standard_cost=standard_cost,
            on_hand=on_hand,
            non_conform=0,
        )

    def test_lookup_returns_one_row_per_wip_with_fgs_inventory_and_work_centers(self):
        WipAssociation.objects.create(fg="FG-A", wip="W1")
        WipAssociation.objects.create(fg="FG-A", wip="W2")
        WipAssociation.objects.create(fg="FG-B", wip="W1")
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 1), work_center="CUT", quantity=5
        )
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 10), work_center="FAB", quantity=7
        )
        WipDemandRecord.objects.create(
            wip="W2", calendar_day=date(2026, 2, 2), work_center="CONTOUR", quantity=3
        )
        self._inventory(
            "W1",
            description="WIP one",
            standard_cost="1.234567",
            on_hand=20,
        )
        self._inventory(
            "W2",
            description="WIP two",
            standard_cost="2.5",
            on_hand=10,
        )

        payload = self._lookup("FG-A").json()

        self.assertEqual(payload["as_of"], "2026-02-05")
        self.assertEqual(payload["unmatched"], [])
        self.assertEqual(
            [result["item_number"] for result in payload["results"]],
            ["W1", "W2"],
        )
        w1 = payload["results"][0]
        self.assertEqual(w1["associated_fgs"], ["FG-A", "FG-B"])
        self.assertEqual(w1["description"], "WIP one")
        self.assertEqual(Decimal(w1["standard_cost"]), Decimal("1.234567"))
        self.assertEqual(w1["on_hand"], "20.00")
        self.assertEqual(w1["needs_to_ship"], "5.000")
        self.assertEqual(w1["status"], "Good to go")
        self.assertIsNone(w1["shortfall"])
        self.assertEqual(w1["work_centers"], ["CUT", "FAB"])
        self.assertEqual(w1["as_of_date"], "2026-02-05")
        w2 = payload["results"][1]
        self.assertEqual(w2["associated_fgs"], ["FG-A"])
        self.assertEqual(w2["needs_to_ship"], "3.000")
        self.assertEqual(w2["status"], "Good to go")

    def test_lookup_sums_cumulative_wip_demand_through_as_of_date(self):
        WipAssociation.objects.create(fg="FG", wip="W1")
        for day, quantity in (
            (date(2026, 2, 1), 4),
            (date(2026, 2, 5), 6),
            (date(2026, 2, 6), 100),
        ):
            WipDemandRecord.objects.create(
                wip="W1", calendar_day=day, work_center="CUT", quantity=quantity
            )
        self._inventory("W1", on_hand=1000)

        result = self._lookup("FG", as_of="2026-02-05").json()["results"][0]

        self.assertEqual(result["needs_to_ship"], "10.000")
        self.assertEqual(result["status"], "Good to go")

    def test_lookup_deduplicates_wip_reached_from_fg_and_wip_inputs(self):
        WipAssociation.objects.create(fg="FG", wip="W1")
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 1), work_center="CUT", quantity=2
        )
        self._inventory("W1", on_hand=5)

        results = self._lookup("FG, W1, w1").json()["results"]

        self.assertEqual(len(results), 1)
        self.assertEqual(results[0]["item_number"], "W1")
        self.assertEqual(results[0]["associated_fgs"], ["FG"])

    def test_lookup_uses_latest_inventory_row_for_each_wip(self):
        WipAssociation.objects.create(fg="FG", wip="W1")
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 1), work_center="CUT", quantity=10
        )
        self._inventory("W1", description="Old", standard_cost="1", on_hand=5)
        self._inventory("W1", description="New", standard_cost="2.5", on_hand=9)

        result = self._lookup("FG").json()["results"][0]

        self.assertEqual(result["description"], "New")
        self.assertEqual(Decimal(result["standard_cost"]), Decimal("2.5"))
        self.assertEqual(result["on_hand"], "9.00")
        self.assertEqual(result["status"], "Make more")
        self.assertEqual(result["shortfall"], "1.000")

    def test_lookup_treats_missing_wip_inventory_as_zero_on_hand(self):
        WipAssociation.objects.create(fg="FG", wip="W1")
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 1), work_center="CUT", quantity=4
        )
        self._inventory("OTHER", on_hand=1)

        result = self._lookup("FG").json()["results"][0]

        self.assertIsNone(result["standard_cost"])
        self.assertEqual(result["on_hand"], "0")
        self.assertEqual(result["status"], "Make more")
        self.assertEqual(result["shortfall"], "4.000")

    def test_lookup_reports_inventory_only_wip_without_requirement_data(self):
        self._inventory(
            "W1",
            item_class="WP",
            description="Inventory only WIP",
            standard_cost="3.75",
            on_hand=3,
        )

        result = self._lookup("W1").json()["results"][0]

        self.assertEqual(result["description"], "Inventory only WIP")
        self.assertEqual(result["on_hand"], "3.00")
        self.assertIsNone(result["needs_to_ship"])
        self.assertEqual(result["status"], "No requirement data")
        self.assertEqual(result["work_centers"], [])

    def test_lookup_reports_status_when_inventory_is_not_loaded(self):
        WipAssociation.objects.create(fg="FG", wip="W1")
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 1), work_center="CUT", quantity=4
        )

        payload = self._lookup("FG").json()
        result = payload["results"][0]

        self.assertFalse(payload["inventory_loaded"])
        self.assertIsNone(result["on_hand"])
        self.assertIsNone(result["standard_cost"])
        self.assertEqual(result["status"], "Inventory not loaded")

    def test_lookup_reports_finished_goods_without_wip_mapping(self):
        payload = self._lookup("UNKNOWN-FG").json()

        self.assertEqual(payload["results"], [])
        self.assertEqual(payload["unmatched"], ["UNKNOWN-FG"])

    def test_lookup_rejects_missing_or_invalid_as_of_date(self):
        missing_date = self.client.get(
            reverse("calendar_lookup"), {"materials": "W1"}
        )
        invalid_date = self.client.get(
            reverse("calendar_lookup"),
            {"materials": "W1", "date": "not-a-date"},
        )

        self.assertEqual(missing_date.status_code, 400)
        self.assertIn("error", missing_date.json())
        self.assertEqual(invalid_date.status_code, 400)
        self.assertIn("error", invalid_date.json())


class InventoryLevelTableTests(TestCase):
    def _context(self):
        with patch("excel_thing.views.render") as render_mock:
            index_view(RequestFactory().get(reverse("index")))
        return render_mock.call_args.args[2]

    def _inventory(
        self,
        item_number,
        *,
        item_class="WP",
        description="",
        standard_cost="1",
        on_hand=0,
    ):
        return Inventory.objects.create(
            item_class=item_class,
            item_number=item_number,
            revision="",
            description=description,
            standard_cost=standard_cost,
            on_hand=on_hand,
            non_conform=0,
        )

    def test_dashboard_lists_only_inventory_wips_with_lookup_details(self):
        self._inventory(
            "W1",
            description="Seat",
            standard_cost="1.236",
            on_hand=8,
        )
        self._inventory(
            "FG1",
            item_class="FG",
            description="Finished good",
            standard_cost="9",
            on_hand=100,
        )
        WipAssociation.objects.create(fg="FG-A", wip="W1")
        WipAssociation.objects.create(fg="FG-B", wip="W1")
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 1), work_center="CUT", quantity=5
        )
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 10), work_center="FAB", quantity=7
        )

        context = self._context()

        self.assertEqual(context["inventory_wip_count"], 1)
        self.assertEqual(context["inventory_as_of"], date(2026, 2, 10))
        self.assertEqual(len(context["inventory_rows"]), 1)
        row = context["inventory_rows"][0]
        self.assertEqual(row["item_number"], "W1")
        self.assertEqual(row["associated_fgs"], ["FG-A", "FG-B"])
        self.assertEqual(row["description"], "Seat")
        self.assertEqual(Decimal(row["standard_cost"]), Decimal("1.236"))
        self.assertEqual(row["on_hand"], "8.00")
        self.assertEqual(row["needs_to_ship"], "12.000")
        self.assertEqual(row["status"], "Make more")
        self.assertEqual(row["shortfall"], "4.000")
        self.assertEqual(row["status_class"], "status-make-more")
        self.assertEqual(row["work_centers"], ["CUT", "FAB"])

    def test_inventory_wip_rows_use_latest_inventory_and_handle_missing_demand(self):
        self._inventory(
            "W1", description="Old", standard_cost="1", on_hand=5
        )
        self._inventory(
            "W1", description="New", standard_cost="2.5", on_hand=9
        )
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 1), work_center="CUT", quantity=2
        )
        self._inventory("W2", description="Inventory only", on_hand=3)

        context = self._context()

        self.assertEqual(context["inventory_wip_count"], 2)
        by_wip = {row["item_number"]: row for row in context["inventory_rows"]}
        self.assertEqual(by_wip["W1"]["description"], "New")
        self.assertEqual(Decimal(by_wip["W1"]["standard_cost"]), Decimal("2.5"))
        self.assertEqual(by_wip["W1"]["on_hand"], "9.00")
        self.assertEqual(by_wip["W1"]["status"], "Good to go")
        self.assertEqual(by_wip["W2"]["status"], "No requirement data")
        self.assertIsNone(by_wip["W2"]["needs_to_ship"])
        self.assertEqual(by_wip["W2"]["associated_fgs"], [])
        self.assertEqual(by_wip["W2"]["work_centers"], [])

    def test_inventory_levels_template_renders_lookup_columns_and_status(self):
        self._inventory(
            "W1", description="Seat", standard_cost="1.236", on_hand=8
        )
        WipAssociation.objects.create(fg="FG-A", wip="W1")
        WipDemandRecord.objects.create(
            wip="W1", calendar_day=date(2026, 2, 10), work_center="CUT", quantity=12
        )

        response = self.client.get(reverse("index"))

        self.assertContains(response, "Item Number (WIP)")
        self.assertContains(response, "Associated FG")
        self.assertContains(response, "Needs to Ship")
        self.assertContains(response, "Work Center(s)")
        self.assertContains(response, "Needs to Ship and Status as of 2026-02-10")
        self.assertContains(response, "Make more (4 short)")
        self.assertContains(response, "FG-A")
        self.assertNotContains(response, '<th scope="col">Class</th>')
        self.assertNotContains(response, '<th scope="col">Rev</th>')
        self.assertNotContains(response, '<th scope="col">Non Conform</th>')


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
        WipAssociation.objects.create(fg="startup-fg", wip="WSTARTUP")
        WipRequirement.objects.create(wip="WSTARTUP", required_quantity=1)
        WipDemandRecord.objects.create(
            wip="WSTARTUP",
            calendar_day=date(2026, 2, 3),
            work_center="CUT",
            quantity=1,
        )
        user = get_user_model().objects.create_user(
            username="kept-user", password="unused"
        )
        runserver_handle.return_value = ""

        call_command("runserver", verbosity=0)

        self.assertEqual(DemandRecord.objects.count(), 0)
        self.assertEqual(Inventory.objects.count(), 0)
        self.assertEqual(WipAssociation.objects.count(), 0)
        self.assertEqual(WipRequirement.objects.count(), 0)
        self.assertEqual(WipDemandRecord.objects.count(), 0)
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
        WipAssociation.objects.create(fg="startup-fg", wip="WSTARTUP")
        WipRequirement.objects.create(wip="WSTARTUP", required_quantity=1)
        WipDemandRecord.objects.create(
            wip="WSTARTUP",
            calendar_day=date(2026, 2, 3),
            work_center="CUT",
            quantity=1,
        )
        user = get_user_model().objects.create_user(
            username="kept-user", password="unused"
        )
        output = StringIO()

        call_command("clear_imported_data", stdout=output)

        self.assertEqual(DemandRecord.objects.count(), 0)
        self.assertEqual(Inventory.objects.count(), 0)
        self.assertEqual(LegacyInventory.objects.count(), 0)
        self.assertEqual(WipAssociation.objects.count(), 0)
        self.assertEqual(WipRequirement.objects.count(), 0)
        self.assertEqual(WipDemandRecord.objects.count(), 0)
        self.assertTrue(get_user_model().objects.filter(pk=user.pk).exists())
        self.assertIn("Cleared 6 imported record(s).", output.getvalue())

        with patch("excel_thing.views.render") as render_mock:
            index_view(RequestFactory().get(reverse("index")))

        context = render_mock.call_args.args[2]
        self.assertEqual(list(context["demand_records"]), [])
        self.assertEqual(context["inventory_rows"], [])
        self.assertEqual(context["inventory_wip_count"], 0)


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