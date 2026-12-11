# excel-thing

A small Django dashboard for importing an "Items Demand per Work Center"
workbook (or a legacy ZSS demand workbook) and an inventory workbook, then
filtering the imported demand rows and checking WIP-centric calendar
availability.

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
material/demand rows. Instead, their dated quantities are stored per date for
the Calendar Availability tab, summed into a WIP requirement, and their `FG`
cell defines FG-to-WIP associations. An FG cell may contain several part
numbers separated by new lines. Legacy ZSS uploads keep their existing behavior
and clear the WIP associations, requirements, and dated WIP demand.

Each demand upload replaces demand records, associations, WIP requirements, and
dated WIP demand. After upgrading to the dated WIP demand schema, re-import the
Items Demand per Work Center workbook once so cumulative needs-to-ship can be
calculated. Imported inventory, demand, association, and requirement records
are stored in the configured database (`DATABASE_URL` when available). Uploads
replace all rows of the corresponding model, so they are protected by a login in
production.

## Calendar availability

The results panel has two tabs: `Table` and `Calendar Availability`. The
`Calendar Availability` tab accepts imported part numbers (FG or WIP) plus one
as-of date and returns one row per WIP with the associated FGs, description,
standard cost, OnHand, Needs to Ship, status, and work center(s).

Needs to Ship is the gross cumulative quantity from the imported Items Demand
workbook for that WIP on or before the chosen date. It is not reduced by
inventory. OnHand and Standard Cost come only from the uploaded Inventory Level
workbook; when an item appears more than once, the last row in the sheet wins.
Work centers come from the imported WIP rows. FG inputs resolve to their
explicitly associated WIPs, and WIP inputs also show the FGs that map to them.
Associations are not inferred from similar `W` numbers.

A WIP is `Good to go` when OnHand meets or exceeds Needs to Ship and `Make more`
when it does not; the shortfall is shown. If no inventory workbook is loaded,
the status is `Inventory not loaded`. If no dated WIP demand is loaded for a
WIP, the status is `No requirement data`. Inputs without an FG-to-WIP mapping
are listed as unmatched instead of producing a row.

Set `REQUIRE_UPLOAD_LOGIN=false` only on a trusted/private deployment where
unauthenticated uploads are acceptable. In local development (`DEBUG` on) the
gate is disabled by default. Log in through `/admin/` to upload in production.

Imported data is kept until another upload replaces it. If you want the old
startup behavior, set `CLEAR_IMPORTED_DATA_ON_START=true` to clear imported
inventory, demand, FG-to-WIP, WIP requirement, dated WIP demand, and legacy
inventory records when `runserver` starts.
Django accounts and other application data are not affected. The
`clear_imported_data` management command is always available for manual resets.

## Deployment (Render)

`render.yaml` builds with `build.sh` and starts Gunicorn. Render sets `RENDER`
to the lowercase string `true`; the settings detect that value so `DEBUG` is
off in production. Set a strong `SECRET_KEY` (the deployment generates one).
`RENDER_EXTERNAL_HOSTNAME` is added to `ALLOWED_HOSTS` and `CSRF_TRUSTED_ORIGINS`
automatically, and the forwarded HTTPS protocol is honored for SSL redirects.

The Inventory levels table lists one row per WIP found in the Inventory Level
workbook (`CL = WP` or item numbers starting with `W`) and uses the same columns
as the Calendar Availability lookup: Item Number (WIP), Associated FG,
Description, Standard Cost, OnHand, Needs to Ship, Status, and Work Center(s).
When a WIP appears more than once in Inventory, the latest row wins. Needs to
Ship and Status use the latest imported WIP demand date, which is shown above
the table. The table is paginated at 100 WIP rows per page because the sample
workbook contains thousands of rows.
