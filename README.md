# excel-thing

A small Django dashboard for importing an "Items Demand per Work Center"
workbook (or a legacy ZSS demand workbook) and an inventory workbook, then
filtering the imported demand rows and looking up finished-good WIP parts.

## Local development

Install dependencies from `requirements.txt` and run `python manage.py migrate`
before `python manage.py runserver`.

Local development trusts the standard `localhost:8000` and `127.0.0.1:8000`
origins over HTTP and HTTPS for Django CSRF checks. For another host or port,
set `CSRF_TRUSTED_ORIGINS` to a comma-separated list of full origins, including
the scheme (for example, `https://example.com`). `ALLOWED_HOSTS` defaults to
`localhost`, `127.0.0.1`, and `[::1]`; add more hosts with the `ALLOWED_HOSTS`
environment variable (comma-separated).

## Imports

Demand imports accept an "Items Demand per Work Center" workbook or a legacy
ZSS Analysis workbook; the format is detected from the workbook headers. For
the Items Demand per Work Center format, `Sheet1` is imported: FG rows produce
`Actual Requirements` records for every nonblank dated quantity (including
zeros) and one `On-Hand Stock` record from the workbook's `On Hand` value.

WIP rows (`CL = WP` or item numbers starting with `W`) are not imported as
material/demand rows. Instead, their dated quantities are summed into a WIP
requirement, and their `FG` cell defines FG-to-WIP associations. An FG cell may
contain several part numbers separated by new lines. Legacy ZSS uploads keep
their existing behavior and clear the WIP associations and requirements.

Each demand upload replaces demand records, associations, and WIP requirements.
Imported inventory, demand, association, and requirement records are stored in
the configured database (`DATABASE_URL` when available). Uploads replace all
rows of the corresponding model, so they are protected by a login in production.

## Finished Good to WIP lookup

The dashboard resolves a Finished Good (FG) material number to the Work-In-
Process (WIP) parts listed for it in the imported demand workbook. The
association is explicit, not based on similar `W` numbers: for example,
`1065748001 -> W1058479001`, `SPL34908D01` maps to six WIPs, and
`W1026315001` is associated with both `1038047001` and `10380470011`. An FG
cell can list multiple FGs for the same WIP, and one FG can appear on several
WIP rows.
Leading zeros are ignored for numeric FG numbers, while alphanumeric codes are
matched case-insensitively.

The lookup panel accepts a list of FG numbers and shows one result row per
FG/WIP pair with the WIP requirement, current inventory on hand, and a status.
Inventory on hand comes from the most recent matching row for the WIP item
number in the uploaded Inventory Level workbook; when an item appears more than
once, the last row in the sheet wins. A WIP is `Good` when inventory meets the
requirement and `Make more` when it does not; the shortfall is shown. If no
inventory workbook is loaded, the status is `Inventory not loaded`. If no WIP
requirements are loaded, the status is `No requirement data`.

WIPs also appear in the WIP column immediately to the right of Material Number
in the demand and calendar views. When no association exists in the imported
demand workbook, the UI displays `No WIP found`.

Set `REQUIRE_UPLOAD_LOGIN=false` only on a trusted/private deployment where
unauthenticated uploads are acceptable. In local development (`DEBUG` on) the
gate is disabled by default. Log in through `/admin/` to upload in production.

Imported data is kept until another upload replaces it. If you want the old
startup behavior, set `CLEAR_IMPORTED_DATA_ON_START=true` to clear imported
inventory, demand, FG-to-WIP, WIP requirement, and legacy inventory records
when `runserver` starts.
Django accounts and other application data are not affected. The
`clear_imported_data` management command is always available for manual resets.

## Deployment (Render)

`render.yaml` builds with `build.sh` and starts Gunicorn. Render sets `RENDER`
to the lowercase string `true`; the settings detect that value so `DEBUG` is
off in production. Set a strong `SECRET_KEY` (the deployment generates one).
`RENDER_EXTERNAL_HOSTNAME` is added to `ALLOWED_HOSTS` and `CSRF_TRUSTED_ORIGINS`
automatically, and the forwarded HTTPS protocol is honored for SSL redirects.

The inventory table is paginated at 100 rows per page because the sample
workbook contains thousands of rows.
