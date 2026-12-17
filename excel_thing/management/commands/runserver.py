from django.conf import settings
from django.contrib.staticfiles.management.commands.runserver import (
    Command as RunserverCommand,
)
from django.core.management import call_command


class Command(RunserverCommand):
    def handle(self, *args, **options):
        if settings.CLEAR_IMPORTED_DATA_ON_START:
            call_command("clear_imported_data", stdout=self.stdout)
        return super().handle(*args, **options)
