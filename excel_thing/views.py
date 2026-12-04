import re
import zipfile
from decimal import Decimal, InvalidOperation
from functools import wraps
from pathlib import Path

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
from django.utils.dateparse import parse_date
from openpyxl.utils.exceptions import InvalidFileException
from xlrd.biffh import XLRDError

from .forms import DemandUploadForm, InventoryUploadForm
from .models import DemandRecord, Inventory, WipAssociation, WipRequirement
from .utils import (
    build_wip_association_index,
    get_work_center_for_material,
    normalize_part_key,
    normalize_wip_key,
    wips_for_fg,
)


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
    "cl": "CL",
    "fg": "FG",
    "class": "Class",
    "workcenter": "Work Center",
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
        if hasattr(upload, "seek"):
            upload.seek(0)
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


def _normalized_header(value):
    return re.sub(r"[^a-z0-9]", "", str(value).casefold())


def _detect_import_format(upload):
    """Return (format, sheet_name, header_row) for a supported demand workbook."""
    workbook = None
    try:
        if hasattr(upload, "seek"):
            upload.seek(0)
        workbook = pd.ExcelFile(upload)
        for sheet_name in workbook.sheet_names:
            preview = pd.read_excel(
                workbook,
                sheet_name=sheet_name,
                header=None,
                nrows=8,
                dtype=object,
            )
            for header_row, row in preview.iterrows():
                headers = [_normalized_header(value) for value in row.iloc[:4]]
                if headers[:3] == ["cl", "fg", "itemnumber"]:
                    return "items_demand", sheet_name, int(header_row)
                if (
                    len(headers) == 4
                    and headers[0] == "material"
                    and headers[2] == "unitofmeasure"
                    and headers[3] == "calendarday"
                ):
                    return "zss", sheet_name, int(header_row)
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
    finally:
        if workbook is not None:
            workbook.close()
        if hasattr(upload, "seek"):
            upload.seek(0)

    raise ImportValidationError(
        "Unrecognized demand workbook format. Upload an Items Demand per Work "
        "Center workbook or ZSS_ANALYSIS... workbook."
    )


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


def _demand_records(upload, sheet_name=0, header_row=2):
    dataframe = _read_workbook(
        upload, sheet_name=sheet_name, header=header_row, dtype=object
    )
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
            calendar_day = _date_value(column, header_row + 1)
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
    for row_number, (_, row) in enumerate(
        dataframe.iterrows(), start=header_row + 2
    ):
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


def _items_demand_records(upload, sheet_name, header_row):
    """Import Items Demand data; WIP rows become requirements, not items."""
    required_columns = ("cl", "fg", "itemnumber", "onhand", "workcenter")
    dataframe = _read_workbook(
        upload, sheet_name=sheet_name, header=header_row, dtype=object
    )
    columns = _normalized_columns(dataframe, required_columns)
    required_actual_columns = {columns[name] for name in required_columns}

    date_columns = []
    for column in dataframe.columns:
        if column in required_actual_columns:
            continue
        try:
            calendar_day = _date_value(column, header_row + 1)
        except ImportValidationError:
            continue
        date_columns.append((column, calendar_day))
    date_columns.sort(key=lambda pair: pair[1])

    if not date_columns:
        raise ImportValidationError(
            "The demand workbook must contain at least one dated quantity column."
        )

    records = []
    association_pairs = set()
    wip_requirements = {}
    on_hand_items = set()
    for row_number, (_, row) in enumerate(
        dataframe.iterrows(), start=header_row + 2
    ):
        item_number = _text_value(
            row[columns["itemnumber"]], "Item Number", row_number, 50
        )
        if not item_number:
            continue

        item_class = _text_value(row[columns["cl"]], "CL", row_number, 50)
        work_center = _text_value(
            row[columns["workcenter"]], "Work Center", row_number, 50
        )
        if not work_center:
            work_center = get_work_center_for_material(item_number)

        is_wip_row = (
            item_class.casefold() == "wp" or item_number.upper().startswith("W")
        )
        if is_wip_row:
            wip_key = normalize_wip_key(item_number)
            if wip_key:
                requirement = wip_requirements.setdefault(
                    wip_key,
                    {
                        "wip": wip_key,
                        "required_quantity": Decimal("0"),
                        "work_center": work_center,
                    },
                )
                if not requirement["work_center"] and work_center:
                    requirement["work_center"] = work_center
                for column, _ in date_columns:
                    quantity = row[column]
                    if _is_blank(quantity):
                        continue
                    requirement["required_quantity"] += _decimal_value(
                        quantity,
                        "Quantity",
                        row_number,
                        max_digits=13,
                        decimal_places=3,
                    )

            if not _is_blank(row[columns["fg"]]):
                for fg in re.split(r"[\r\n]+", str(row[columns["fg"]])):
                    fg = _text_value(fg, "FG", row_number, 50)
                    if fg and wip_key:
                        association_pairs.add((fg, wip_key))
            continue

        for column, calendar_day in date_columns:
            quantity = row[column]
            if _is_blank(quantity):
                continue
            records.append(
                DemandRecord(
                    material=item_number,
                    description="",
                    unit="",
                    record_type="Actual Requirements",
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

        on_hand = row[columns["onhand"]]
        if not _is_blank(on_hand) and item_number not in on_hand_items:
            on_hand_items.add(item_number)
            records.append(
                DemandRecord(
                    material=item_number,
                    description="",
                    unit="",
                    record_type="On-Hand Stock",
                    work_center=work_center,
                    calendar_day=date_columns[0][1],
                    quantity=_decimal_value(
                        on_hand,
                        "On Hand",
                        row_number,
                        max_digits=13,
                        decimal_places=3,
                    ),
                )
            )

    if not records and not wip_requirements:
        raise ImportValidationError(
            "The demand workbook must contain at least one dated quantity "
            "or on-hand value."
        )

    associations = [
        WipAssociation(fg=fg, wip=wip) for fg, wip in sorted(association_pairs)
    ]
    requirements = [
        WipRequirement(
            wip=data["wip"],
            required_quantity=data["required_quantity"],
            work_center=data["work_center"],
        )
        for _, data in sorted(wip_requirements.items())
    ]
    return records, associations, requirements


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
        import_format, sheet_name, header_row = _detect_import_format(upload)
        if import_format == "items_demand":
            records, associations, requirements = _items_demand_records(
                upload, sheet_name, header_row
            )
        else:
            records = _demand_records(upload, sheet_name, header_row)
            associations = []
            requirements = []
    except ImportValidationError as exc:
        messages.error(request, f"Demand upload failed: {exc}")
        return redirect("index")

    with transaction.atomic():
        DemandRecord.objects.all().delete()
        WipAssociation.objects.all().delete()
        WipRequirement.objects.all().delete()
        DemandRecord.objects.bulk_create(records, batch_size=1000)
        WipAssociation.objects.bulk_create(associations, batch_size=1000)
        WipRequirement.objects.bulk_create(requirements, batch_size=1000)

    row_word = "row" if len(records) == 1 else "rows"
    association_word = "association" if len(associations) == 1 else "associations"
    requirement_word = "requirement" if len(requirements) == 1 else "requirements"
    messages.success(
        request,
        f"Demand data replaced with {len(records)} {row_word}, "
        f"{len(associations)} FG-to-WIP {association_word}, and "
        f"{len(requirements)} WIP {requirement_word} from {upload.name}.",
    )
    return redirect("index")


@upload_login_required
def upload_inventory(request):
    return _replace_data(
        request, InventoryUploadForm, Inventory, _inventory_records, "Inventory"
    )


def _wip_index():
    associations = WipAssociation.objects.values_list("fg", "wip")
    return build_wip_association_index(associations)


def _static_asset_version():
    """Return a version key so browsers reload changed dashboard assets."""
    static_dir = Path(__file__).resolve().parent / "static" / "excel_thing"
    mtimes = []
    for relative_path in ("css/styles.css", "js/auto_upload.js"):
        try:
            mtimes.append((static_dir / relative_path).stat().st_mtime)
        except OSError:
            continue
    return int(max(mtimes)) if mtimes else ""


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
            "demand_loaded": bool(demand_records),
            "demand_date_min": demand_records[0].calendar_day if demand_records else None,
            "demand_date_max": demand_records[-1].calendar_day if demand_records else None,
            "inventory_items": inventory_page.object_list,
            "inventory_page": inventory_page,
            "inventory_loaded": Inventory.objects.exists(),
            "associations_loaded": WipAssociation.objects.exists(),
            "requirements_loaded": WipRequirement.objects.exists(),
            "require_upload_login": settings.REQUIRE_UPLOAD_LOGIN,
            "asset_version": _static_asset_version(),
        },
    )


def _wip_requirement_index():
    index = {}
    for wip, quantity in WipRequirement.objects.values_list(
        "wip", "required_quantity"
    ):
        key = normalize_wip_key(wip)
        if key:
            index[key] = quantity
    return index


def _inventory_index(normalizer=normalize_wip_key):
    """Return the most recent inventory workbook row for each item number."""
    latest = {}
    rows = Inventory.objects.order_by("pk").values_list(
        "item_number", "on_hand", "description"
    )
    for item_number, on_hand, description in rows:
        key = normalizer(item_number)
        if not key:
            continue
        latest[key] = {
            "on_hand": on_hand or Decimal("0"),
            "description": description or "",
        }
    return latest


def _inventory_on_hand_index(normalizer=normalize_wip_key):
    """Return the most recent on-hand quantity for each inventory item number."""
    return {
        key: row["on_hand"]
        for key, row in _inventory_index(normalizer).items()
    }


def _wip_detail(
    wip,
    requirement_index,
    inventory_index,
    inventory_loaded,
    requirements_loaded,
):
    key = normalize_wip_key(wip)
    required = requirement_index.get(key)
    on_hand = inventory_index.get(key) if inventory_loaded else None
    shortfall = None

    if not requirements_loaded or required is None:
        status = "No requirement data"
    elif not inventory_loaded:
        status = "Inventory not loaded"
    else:
        on_hand = on_hand or Decimal("0")
        if on_hand >= required:
            status = "Good"
        else:
            status = "Make more"
            shortfall = required - on_hand

    return {
        "wip": wip,
        "requirement": str(required) if required is not None else None,
        "on_hand": str(on_hand) if inventory_loaded and on_hand is not None else None,
        "status": status,
        "shortfall": str(shortfall) if shortfall is not None else None,
    }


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
    requirement_index = _wip_requirement_index()
    inventory_loaded = Inventory.objects.exists()
    inventory_index = _inventory_on_hand_index() if inventory_loaded else {}
    requirements_loaded = WipRequirement.objects.exists()

    results = []
    for fg in fgs:
        details = [
            _wip_detail(
                wip,
                requirement_index,
                inventory_index,
                inventory_loaded,
                requirements_loaded,
            )
            for wip in wips_for_fg(fg, wip_index)
        ]
        results.append({"fg": fg, "wips": details})

    return JsonResponse(
        {
            "results": results,
            "associations_loaded": WipAssociation.objects.exists(),
            "requirements_loaded": requirements_loaded,
            "inventory_loaded": inventory_loaded,
        }
    )


def _parse_material_list(raw):
    seen = set()
    materials = []
    for part in re.split(r"[\s,;]+", raw or ""):
        material = part.strip()
        if not material:
            continue
        key = normalize_part_key(material)
        if key is None or key in seen:
            continue
        seen.add(key)
        materials.append(material)
    return materials


def _demand_index():
    index = {}
    for record in DemandRecord.objects.values(
        "material",
        "description",
        "unit",
        "record_type",
        "calendar_day",
        "quantity",
    ):
        key = normalize_part_key(record["material"])
        if key is None:
            continue
        index.setdefault(key, []).append(record)
    return index


def _calendar_availability(materials, date_from, date_to):
    demand_index = _demand_index()
    demand_loaded = bool(demand_index)
    inventory_loaded = Inventory.objects.exists()
    inventory_index = _inventory_index(normalize_part_key) if inventory_loaded else {}
    wip_index = _wip_index()
    requirement_index = _wip_requirement_index()
    wip_inventory_index = _inventory_on_hand_index() if inventory_loaded else {}
    requirements_loaded = WipRequirement.objects.exists()

    results = []
    for material in materials:
        key = normalize_part_key(material)
        material_records = demand_index.get(key, []) if key else []
        in_range_records = [
            record
            for record in material_records
            if date_from <= record["calendar_day"] <= date_to
        ]
        net_demand = sum(
            (
                record["quantity"]
                for record in in_range_records
                if record["record_type"] in ("Actual Requirements", "Open Orders")
            ),
            Decimal("0"),
        )
        inventory_row = inventory_index.get(key) if inventory_loaded and key else None
        on_hand = inventory_row["on_hand"] if inventory_row else None
        difference = on_hand + net_demand if on_hand is not None else None

        detail_record = (
            in_range_records[0]
            if in_range_records
            else (material_records[0] if material_records else None)
        )
        description = (detail_record or {}).get("description") or ""
        unit = (detail_record or {}).get("unit") or ""
        if not description and inventory_row:
            description = inventory_row["description"]

        wip_details = [
            _wip_detail(
                wip,
                requirement_index,
                wip_inventory_index,
                inventory_loaded,
                requirements_loaded,
            )
            for wip in wips_for_fg(material, wip_index)
        ]

        if not material_records and inventory_row is None:
            status = "No data found"
        elif not inventory_loaded:
            status = "Inventory not loaded"
        elif inventory_row is None:
            status = "No inventory"
        elif difference >= 0:
            status = "Available"
        else:
            status = "Short"

        results.append(
            {
                "material": material,
                "description": description,
                "unit": unit,
                "wips": wip_details,
                "net_demand": f"{net_demand:.3f}",
                "on_hand": str(on_hand) if on_hand is not None else None,
                "difference": str(difference) if difference is not None else None,
                "status": status,
                "date_range": {
                    "from": date_from.isoformat(),
                    "to": date_to.isoformat(),
                },
            }
        )

    return results, demand_loaded, inventory_loaded, requirements_loaded


def calendar_lookup_view(request):
    materials = _parse_material_list(request.GET.get("materials", ""))
    date_from = parse_date(request.GET.get("from", ""))
    date_to = parse_date(request.GET.get("to", ""))
    if date_from is None or date_to is None:
        return JsonResponse(
            {"error": "Enter a valid From and To date."}, status=400
        )
    if date_from > date_to:
        return JsonResponse(
            {"error": "The From date must be on or before the To date."},
            status=400,
        )

    results, demand_loaded, inventory_loaded, requirements_loaded = (
        _calendar_availability(materials, date_from, date_to)
    )
    return JsonResponse(
        {
            "results": results,
            "demand_loaded": demand_loaded,
            "inventory_loaded": inventory_loaded,
            "associations_loaded": WipAssociation.objects.exists(),
            "requirements_loaded": requirements_loaded,
            "from": date_from.isoformat(),
            "to": date_to.isoformat(),
        }
    )
