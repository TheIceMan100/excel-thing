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
from django.db.models import Max
from django.forms import DecimalField
from django.http import JsonResponse
from django.shortcuts import redirect, render
from django.urls import reverse
from django.utils.dateparse import parse_date
from openpyxl.utils.exceptions import InvalidFileException
from xlrd.biffh import XLRDError

from .forms import DemandUploadForm, InventoryUploadForm
from .models import (
    DemandRecord,
    Inventory,
    WipAssociation,
    WipDemandRecord,
    WipRequirement,
)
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
    wip_demand_rows = {}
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
                for column, calendar_day in date_columns:
                    quantity = row[column]
                    if _is_blank(quantity):
                        continue
                    decimal_quantity = _decimal_value(
                        quantity,
                        "Quantity",
                        row_number,
                        max_digits=13,
                        decimal_places=3,
                    )
                    requirement["required_quantity"] += decimal_quantity
                    demand_key = (wip_key, calendar_day, work_center)
                    wip_demand_rows[demand_key] = (
                        wip_demand_rows.get(demand_key, Decimal("0"))
                        + decimal_quantity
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
    wip_demand_records = [
        WipDemandRecord(
            wip=wip,
            calendar_day=calendar_day,
            work_center=work_center,
            quantity=quantity,
        )
        for (wip, calendar_day, work_center), quantity in sorted(
            wip_demand_rows.items()
        )
    ]
    return records, associations, requirements, wip_demand_records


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
            records, associations, requirements, wip_demand_records = (
                _items_demand_records(upload, sheet_name, header_row)
            )
        else:
            records = _demand_records(upload, sheet_name, header_row)
            associations = []
            requirements = []
            wip_demand_records = []
    except ImportValidationError as exc:
        messages.error(request, f"Demand upload failed: {exc}")
        return redirect("index")

    with transaction.atomic():
        DemandRecord.objects.all().delete()
        WipAssociation.objects.all().delete()
        WipRequirement.objects.all().delete()
        WipDemandRecord.objects.all().delete()
        DemandRecord.objects.bulk_create(records, batch_size=1000)
        WipAssociation.objects.bulk_create(associations, batch_size=1000)
        WipRequirement.objects.bulk_create(requirements, batch_size=1000)
        WipDemandRecord.objects.bulk_create(wip_demand_records, batch_size=1000)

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
    inventory_as_of = WipDemandRecord.objects.aggregate(
        latest=Max("calendar_day")
    )["latest"]
    inventory_wip_keys = _inventory_wip_keys()
    inventory_page = Paginator(inventory_wip_keys, 100).get_page(
        request.GET.get("inventory_page")
    )
    availability_indexes = _availability_indexes(inventory_as_of)
    inventory_rows = [
        _wip_availability_row(key, inventory_as_of, availability_indexes)
        for key in inventory_page.object_list
    ]
    return render(
        request,
        "excel_thing/index.html",
        {
            "demand_records": demand_records,
            "demand_data": demand_data,
            "demand_loaded": bool(demand_records),
            "demand_date_min": demand_records[0].calendar_day if demand_records else None,
            "demand_date_max": demand_records[-1].calendar_day if demand_records else None,
            "inventory_rows": inventory_rows,
            "inventory_page": inventory_page,
            "inventory_wip_count": len(inventory_wip_keys),
            "inventory_as_of": inventory_as_of,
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
        "item_number", "on_hand", "description", "standard_cost"
    )
    for item_number, on_hand, description, standard_cost in rows:
        key = normalizer(item_number)
        if not key:
            continue
        latest[key] = {
            "on_hand": on_hand or Decimal("0"),
            "description": description or "",
            "standard_cost": standard_cost,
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


def _inventory_wip_keys():
    """Return sorted WIP keys that appear in the Inventory Level workbook."""
    keys = []
    seen = set()
    for item_number, item_class in Inventory.objects.order_by("pk").values_list(
        "item_number", "item_class"
    ):
        item_number = (item_number or "").strip()
        is_wip = (item_class or "").strip().casefold() == "wp" or (
            item_number.upper().startswith("W")
        )
        if not is_wip:
            continue
        key = normalize_wip_key(item_number)
        if key and key not in seen:
            seen.add(key)
            keys.append(key)
    keys.sort()
    return keys


def _known_wip_keys():
    """Return normalized keys for every WIP known from imported data."""
    keys = set()
    for source in (
        WipAssociation.objects.values_list("wip", flat=True),
        WipRequirement.objects.values_list("wip", flat=True),
        WipDemandRecord.objects.values_list("wip", flat=True),
    ):
        for wip in source:
            key = normalize_wip_key(wip)
            if key:
                keys.add(key)
    for item_number, item_class in Inventory.objects.values_list(
        "item_number", "item_class"
    ):
        if (item_class or "").strip().casefold() == "wp":
            key = normalize_wip_key(item_number)
            if key:
                keys.add(key)
    return keys


def _fg_index_for_wips():
    """Return associated finished goods keyed by normalized WIP item number."""
    index = {}
    for fg, wip in WipAssociation.objects.values_list("fg", "wip"):
        key = normalize_wip_key(wip)
        if not key or not fg:
            continue
        bucket = index.setdefault(key, [])
        if fg not in bucket:
            bucket.append(fg)
    for bucket in index.values():
        bucket.sort()
    return index


def _wip_work_center_index():
    """Return the work centers used to make each WIP."""
    index = {}
    for source in (
        WipDemandRecord.objects.values_list("wip", "work_center"),
        WipRequirement.objects.values_list("wip", "work_center"),
    ):
        for wip, work_center in source:
            key = normalize_wip_key(wip)
            work_center = (work_center or "").strip()
            if not key or not work_center:
                continue
            bucket = index.setdefault(key, [])
            if work_center not in bucket:
                bucket.append(work_center)
    for bucket in index.values():
        bucket.sort()
    return index


def _wip_demand_totals(as_of_date):
    """Sum dated WIP quantities through the chosen date, keyed by WIP."""
    totals = {}
    demand_keys = set()
    for wip, calendar_day, quantity in WipDemandRecord.objects.values_list(
        "wip", "calendar_day", "quantity"
    ):
        key = normalize_wip_key(wip)
        if not key:
            continue
        demand_keys.add(key)
        if as_of_date is not None and calendar_day <= as_of_date:
            totals[key] = totals.get(key, Decimal("0")) + (quantity or Decimal("0"))
    return totals, demand_keys


def _availability_indexes(as_of_date):
    """Build the shared lookup indexes used by WIP availability rows."""
    inventory_loaded = Inventory.objects.exists()
    demand_totals, demand_keys = _wip_demand_totals(as_of_date)
    return {
        "inventory_loaded": inventory_loaded,
        "inventory_index": _inventory_index() if inventory_loaded else {},
        "wip_index": _wip_index(),
        "known_wip_keys": _known_wip_keys(),
        "fg_index": _fg_index_for_wips(),
        "work_center_index": _wip_work_center_index(),
        "demand_totals": demand_totals,
        "demand_keys": demand_keys,
        "requirements_loaded": WipRequirement.objects.exists(),
    }


def _wip_availability_row(key, as_of_date, indexes):
    key = normalize_wip_key(key)
    if not key:
        return None

    inventory_loaded = indexes["inventory_loaded"]
    inventory_row = (
        indexes["inventory_index"].get(key) if inventory_loaded else None
    )
    on_hand = inventory_row["on_hand"] if inventory_row else None
    description = inventory_row["description"] if inventory_row else ""
    standard_cost = inventory_row["standard_cost"] if inventory_row else None
    has_demand = key in indexes["demand_keys"]
    needs_to_ship = (
        indexes["demand_totals"].get(key, Decimal("0")) if has_demand else None
    )

    if not has_demand:
        status = "No requirement data"
    elif not inventory_loaded:
        status = "Inventory not loaded"
    else:
        if on_hand is None:
            on_hand = Decimal("0")
        status = "Good to go" if on_hand >= needs_to_ship else "Make more"

    shortfall = (
        needs_to_ship - on_hand
        if status == "Make more" and needs_to_ship is not None
        else None
    )
    status_class = {
        "Good to go": "status-good",
        "Make more": "status-make-more",
    }.get(status, "status-unknown")

    return {
        "item_number": key,
        "associated_fgs": indexes["fg_index"].get(key, []),
        "description": description,
        "standard_cost": str(standard_cost) if standard_cost is not None else None,
        "on_hand": str(on_hand) if on_hand is not None else None,
        "needs_to_ship": (
            f"{needs_to_ship:.3f}" if needs_to_ship is not None else None
        ),
        "status": status,
        "status_class": status_class,
        "shortfall": str(shortfall) if shortfall is not None else None,
        "work_centers": indexes["work_center_index"].get(key, []),
        "as_of_date": as_of_date.isoformat() if as_of_date else None,
    }


def _calendar_availability(materials, as_of_date):
    indexes = _availability_indexes(as_of_date)
    demand_loaded = bool(indexes["demand_keys"])

    selected_wips = {}
    unmatched = []

    def add_wip(wip):
        key = normalize_wip_key(wip)
        if key and key not in selected_wips:
            selected_wips[key] = key

    for material in materials:
        raw = str(material).strip()
        key = normalize_wip_key(raw)
        is_wip = key in indexes["known_wip_keys"] or raw.upper().startswith("W")
        if is_wip:
            add_wip(raw)
            continue
        associated_wips = wips_for_fg(material, indexes["wip_index"])
        if associated_wips:
            for wip in associated_wips:
                add_wip(wip)
        else:
            unmatched.append(material)

    results = [
        _wip_availability_row(key, as_of_date, indexes)
        for key in sorted(selected_wips)
    ]

    return (
        results,
        unmatched,
        demand_loaded,
        indexes["inventory_loaded"],
        indexes["requirements_loaded"],
    )


def calendar_lookup_view(request):
    materials = _parse_material_list(request.GET.get("materials", ""))
    as_of_date = parse_date(request.GET.get("date", ""))
    if as_of_date is None:
        return JsonResponse({"error": "Enter a valid as-of date."}, status=400)

    (
        results,
        unmatched,
        demand_loaded,
        inventory_loaded,
        requirements_loaded,
    ) = _calendar_availability(materials, as_of_date)
    return JsonResponse(
        {
            "results": results,
            "unmatched": unmatched,
            "demand_loaded": demand_loaded,
            "inventory_loaded": inventory_loaded,
            "associations_loaded": WipAssociation.objects.exists(),
            "requirements_loaded": requirements_loaded,
            "as_of": as_of_date.isoformat(),
        }
    )
