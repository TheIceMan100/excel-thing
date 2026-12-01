import re
import zipfile
from decimal import InvalidOperation
from functools import wraps

import pandas as pd
from django.conf import settings
from django.contrib import messages
from django.contrib.auth.views import redirect_to_login
from django.core.exceptions import ValidationError
from django.core.paginator import Paginator
from django.db import transaction
from django.forms import DecimalField
from django.http import JsonResponse
from django.shortcuts import redirect, render
from django.urls import reverse
from openpyxl.utils.exceptions import InvalidFileException
from xlrd.biffh import XLRDError

from .forms import DemandUploadForm, InventoryUploadForm
from .models import DemandRecord, Inventory
from .utils import build_wip_prefix_index, get_work_center_for_material, wips_for_fg


class ImportValidationError(ValueError):
    pass


def upload_login_required(view_func):
    """Gate destructive uploads when REQUIRE_UPLOAD_LOGIN is enabled."""
    @wraps(view_func)
    def wrapped(request, *args, **kwargs):
        if settings.REQUIRE_UPLOAD_LOGIN and not request.user.is_authenticated:
            return redirect_to_login(reverse("index"), reverse("admin:login"))
        return view_func(request, *args, **kwargs)

    return wrapped


COLUMN_LABELS = {
    "material": "Material",
    "calendarday": "CalendarDay",
    "quantity": "Quantity",
    "class": "Class",
    "itemnumber": "Item Number",
    "rev": "Rev",
    "description": "Description",
    "standardcost": "StandardCost",
    "onhand": "OnHand",
    "nonconform": "Non Conform",
}
HEADER_ALIASES = {"revision": "rev"}


def _read_workbook(upload, **read_options):
    try:
        return pd.read_excel(upload, **read_options)
    except (
        ImportError,
        InvalidFileException,
        OSError,
        ValueError,
        XLRDError,
        zipfile.BadZipFile,
    ) as exc:
        raise ImportValidationError(
            "The file could not be read as an Excel workbook."
        ) from exc


def _normalized_columns(dataframe, required_columns):
    columns = {}
    for column in dataframe.columns:
        normalized = re.sub(r"[^a-z0-9]", "", str(column).casefold())
        normalized = HEADER_ALIASES.get(normalized, normalized)
        if normalized in columns:
            raise ImportValidationError(
                f"The workbook has duplicate column names: {column}."
            )
        columns[normalized] = column

    missing = [column for column in required_columns if column not in columns]
    if missing:
        names = ", ".join(COLUMN_LABELS.get(column, column) for column in missing)
        raise ImportValidationError(f"Required column(s) missing: {names}.")
    return columns


def _is_blank(value):
    if value is None:
        return True
    if isinstance(value, str):
        return not value.strip()
    return bool(pd.isna(value))


def _text_value(value, field, row_number, max_length, required=False):
    if _is_blank(value):
        if required:
            raise ImportValidationError(
                f"Row {row_number}: {field} must not be blank."
            )
        return ""
    if isinstance(value, (int, float)) and float(value).is_integer():
        value = str(int(value))
    else:
        value = str(value).strip()
    if len(value) > max_length:
        raise ImportValidationError(
            f"Row {row_number}: {field} exceeds {max_length} characters."
        )
    return value


def _decimal_value(value, field, row_number, max_digits=12, decimal_places=2):
    if _is_blank(value):
        raise ImportValidationError(f"Row {row_number}: {field} must not be blank.")
    try:
        return DecimalField(
            max_digits=max_digits, decimal_places=decimal_places
        ).clean(value)
    except (InvalidOperation, TypeError, ValidationError, ValueError) as exc:
        integer_digits = max_digits - decimal_places
        raise ImportValidationError(
            f"Row {row_number}: {field} must be a number with at most "
            f"{integer_digits} integer digits and {decimal_places} decimal places."
        ) from exc


def _date_value(value, row_number):
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        raise ImportValidationError(
            f"Row {row_number}: CalendarDay must be a valid date."
        )
    return parsed.date()


def _demand_records(upload):
    dataframe = _read_workbook(upload, header=2, dtype=object)
    if len(dataframe.columns) < 5:
        raise ImportValidationError(
            "The demand workbook must include material details and dated quantity columns."
        )

    normalized_headers = [
        re.sub(r"[^a-z0-9]", "", str(column).casefold())
        for column in dataframe.columns[:4]
    ]
    if (
        normalized_headers[0] != "material"
        or normalized_headers[2] != "unitofmeasure"
        or normalized_headers[3] != "calendarday"
    ):
        raise ImportValidationError(
            "The demand workbook must have Material, Description, Unit of measure, "
            "and Calendar Day columns in the expected positions."
        )

    date_columns = []
    for column_index, column in enumerate(dataframe.columns[4:], start=4):
        normalized = re.sub(r"[^a-z0-9]", "", str(column).casefold())
        if normalized == "overallresult":
            continue
        try:
            calendar_day = _date_value(column, 3)
        except ImportValidationError as exc:
            raise ImportValidationError(
                "The demand workbook must use dates for quantity column headers "
                "and may include an Overall Result total column."
            ) from exc
        date_columns.append((column_index, calendar_day))

    if not date_columns:
        raise ImportValidationError(
            "The demand workbook must contain at least one dated quantity column."
        )

    record_types = {
        "on-hand stock": "On-Hand Stock",
        "actual requirements": "Actual Requirements",
        "open orders": "Open Orders",
    }
    records = []
    for row_number, (_, row) in enumerate(dataframe.iterrows(), start=4):
        if all(_is_blank(value) for value in row.iloc[:4]) and all(
            _is_blank(row.iloc[column_index]) for column_index, _ in date_columns
        ):
            continue

        material = _text_value(
            row.iloc[0], "Material", row_number, 50, required=True
        )
        description = _text_value(
            row.iloc[1], "Description", row_number, 255
        )
        unit = _text_value(row.iloc[2], "Unit of measure", row_number, 20)
        raw_record_type = _text_value(
            row.iloc[3], "Calendar Day", row_number, 50, required=True
        )
        normalized_record_type = re.sub(
            r"\s+", " ", raw_record_type.casefold()
        )
        if normalized_record_type not in record_types:
            raise ImportValidationError(
                f"Row {row_number}: unsupported demand row type "
                f"{raw_record_type!r}."
            )
        record_type = record_types[normalized_record_type]
        work_center = get_work_center_for_material(material)

        for column_index, calendar_day in date_columns:
            quantity = row.iloc[column_index]
            if _is_blank(quantity):
                continue
            records.append(
                DemandRecord(
                    material=material,
                    description=description,
                    unit=unit,
                    record_type=record_type,
                    work_center=work_center,
                    calendar_day=calendar_day,
                    quantity=_decimal_value(
                        quantity,
                        "Quantity",
                        row_number,
                        max_digits=13,
                        decimal_places=3,
                    ),
                )
            )

    if not records:
        raise ImportValidationError(
            "The demand workbook must contain at least one dated quantity."
        )
    return records


def _inventory_records(upload):
    dataframe = _read_workbook(upload)
    columns = _normalized_columns(
        dataframe,
        (
            "class",
            "itemnumber",
            "rev",
            "description",
            "standardcost",
            "onhand",
            "nonconform",
        ),
    )
    records = []

    for row_number, (_, row) in enumerate(dataframe.iterrows(), start=2):
        if all(_is_blank(value) for value in row):
            continue
        item_class = row[columns["class"]]
        if not _is_blank(item_class):
            class_label = str(item_class).strip()
            if (
                re.match(r"^total for class\b", class_label, re.IGNORECASE)
                or class_label.casefold() == "grand totals"
                or re.match(r"^[a-z]:[\\/]", class_label, re.IGNORECASE)
            ):
                continue

        records.append(
            Inventory(
                item_class=_text_value(
                    item_class, "Class", row_number, 50, required=True
                ),
                item_number=_text_value(
                    row[columns["itemnumber"]],
                    "Item Number",
                    row_number,
                    50,
                    required=True,
                ),
                revision=_text_value(row[columns["rev"]], "Rev", row_number, 50),
                description=_text_value(
                    row[columns["description"]], "Description", row_number, 255
                ),
                standard_cost=_decimal_value(
                    row[columns["standardcost"]],
                    "StandardCost",
                    row_number,
                    max_digits=24,
                    decimal_places=16,
                ),
                on_hand=_decimal_value(
                    row[columns["onhand"]],
                    "On Hand",
                    row_number,
                    max_digits=14,
                    decimal_places=2,
                ),
                non_conform=_decimal_value(
                    row[columns["nonconform"]],
                    "Non Conform",
                    row_number,
                    max_digits=14,
                    decimal_places=2,
                ),
            )
        )

    if not records:
        raise ImportValidationError(
            "The inventory workbook must contain at least one data row."
        )
    return records


def _replace_data(request, form_class, model, record_builder, label):
    form = form_class(request.POST, request.FILES)
    if not form.is_valid():
        messages.error(request, f"{label} upload failed: {form.errors['excel_file'][0]}")
        return redirect("index")

    upload = form.cleaned_data["excel_file"]
    try:
        records = record_builder(upload)
    except ImportValidationError as exc:
        messages.error(request, f"{label} upload failed: {exc}")
        return redirect("index")

    with transaction.atomic():
        model.objects.all().delete()
        model.objects.bulk_create(records, batch_size=1000)

    row_word = "row" if len(records) == 1 else "rows"
    messages.success(
        request,
        f"{label} data replaced with {len(records)} {row_word} from {upload.name}.",
    )
    return redirect("index")


@upload_login_required
def upload_demand(request):
    form = DemandUploadForm(request.POST, request.FILES)
    if not form.is_valid():
        field_errors = form.errors.get("demand_center_file")
        detail = field_errors[0] if field_errors else form.errors.as_text().strip()
        messages.error(request, f"Demand upload failed: {detail}")
        return redirect("index")

    upload = form.cleaned_data["demand_center_file"]
    try:
        records = _demand_records(upload)
    except ImportValidationError as exc:
        messages.error(request, f"Demand upload failed: {exc}")
        return redirect("index")

    with transaction.atomic():
        DemandRecord.objects.all().delete()
        DemandRecord.objects.bulk_create(records, batch_size=1000)

    row_word = "row" if len(records) == 1 else "rows"
    messages.success(
        request,
        f"Demand data replaced with {len(records)} {row_word} from {upload.name}.",
    )
    return redirect("index")


@upload_login_required
def upload_inventory(request):
    return _replace_data(
        request, InventoryUploadForm, Inventory, _inventory_records, "Inventory"
    )


def _wip_index():
    wip_items = Inventory.objects.filter(item_number__startswith="W").values_list(
        "item_number", flat=True
    )
    return build_wip_prefix_index(wip_items)


def index_view(request):
    demand_records = list(
        DemandRecord.objects.order_by("calendar_day", "material", "record_type")
    )
    wip_index = _wip_index()
    demand_data = [
        {
            "material": record.material,
            "description": record.description or "",
            "unit": record.unit or "",
            "record_type": record.record_type,
            "work_center": record.work_center or "Unknown",
            "calendar_day": record.calendar_day,
            "quantity": record.quantity,
            "wip": wips_for_fg(record.material, wip_index),
        }
        for record in demand_records
    ]
    inventory_page = Paginator(
        Inventory.objects.order_by("item_class", "item_number", "revision"), 100
    ).get_page(request.GET.get("inventory_page"))
    return render(
        request,
        "excel_thing/index.html",
        {
            "demand_records": demand_records,
            "demand_data": demand_data,
            "inventory_items": inventory_page.object_list,
            "inventory_page": inventory_page,
            "inventory_loaded": Inventory.objects.exists(),
            "require_upload_login": settings.REQUIRE_UPLOAD_LOGIN,
        },
    )


def wip_lookup_view(request):
    raw = request.GET.get("fg", "")
    seen = set()
    fgs = []
    for part in re.split(r"[\s,;]+", raw):
        fg = part.strip()
        if not fg:
            continue
        key = fg.casefold()
        if key in seen:
            continue
        seen.add(key)
        fgs.append(fg)

    wip_index = _wip_index()
    results = [{"fg": fg, "wips": wips_for_fg(fg, wip_index)} for fg in fgs]
    return JsonResponse(
        {
            "results": results,
            "inventory_loaded": Inventory.objects.exists(),
        }
    )
