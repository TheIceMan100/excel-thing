# excel-thing

A small Django dashboard for importing a "Demand by Work Center" workbook and
an inventory workbook, then filtering the imported demand rows.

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

Demand imports use one Demand by Work Center workbook. It uses the same format
as a ZSS Analysis workbook regardless of its filename. Its On-Hand Stock,
Actual Requirements, and Open Orders rows are expanded into dated demand
records. Imported inventory and demand records are stored in the configured
database (`DATABASE_URL` when available). Uploads replace all rows of the
corresponding model, so they are protected by a login in production.

## Finished Good to WIP lookup

The dashboard can resolve a Finished Good (FG) material number to associated
Work-In-Process (WIP) parts from the imported Inventory Level workbook. A WIP
is matched when its item number starts with `W` and its numeric prefix starts
with the FG number (leading zeros are ignored), so prefix variants such as
`06369 -> W06369, W06369D01, W63699D01` are included. WIPs are shown in a
dedicated FG-to-WIP lookup panel and in the WIP column immediately to the right
of Material Number in the demand and calendar views. When no matching WIP
exists in the imported inventory, the UI displays `No WIP found`.

Set `REQUIRE_UPLOAD_LOGIN=false` only on a trusted/private deployment where
unauthenticated uploads are acceptable. In local development (`DEBUG` on) the
gate is disabled by default. Log in through `/admin/` to upload in production.

Imported data is kept until another upload replaces it. If you want the old
startup behavior, set `CLEAR_IMPORTED_DATA_ON_START=true` to clear imported
inventory, demand, and legacy inventory records when `runserver` starts.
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
