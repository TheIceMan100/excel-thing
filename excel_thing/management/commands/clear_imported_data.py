from django.core.management.base import BaseCommand
from django.db import transaction

from excel_thing.models import (
    DemandRecord,
    Inventory,
    LegacyInventory,
    WipAssociation,
    WipRequirement,
)


class Command(BaseCommand):
    help = "Remove imported demand, inventory, FG-to-WIP, and WIP requirement data."

    def handle(self, *args, **options):
        with transaction.atomic():
            deleted_count = 0
            for model in (
                DemandRecord,
                Inventory,
                LegacyInventory,
                WipAssociation,
                WipRequirement,
            ):
                deleted, _ = model.objects.all().delete()
                deleted_count += deleted

        self.stdout.write(
            self.style.SUCCESS(
                f"Cleared {deleted_count} imported record(s)."
            )
        )
