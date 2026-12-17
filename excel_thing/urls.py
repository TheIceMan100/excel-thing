from django.urls import path
from .views import (
    calendar_lookup_view,
    index_view,
    upload_demand,
    upload_inventory,
    wip_lookup_view,
)

urlpatterns = [
    path('', index_view, name='index'),
    path('upload/demand/', upload_demand, name='upload_demand'),
    path('upload/inventory/', upload_inventory, name='upload_inventory'),
    path('wip-lookup/', wip_lookup_view, name='wip_lookup'),
    path('calendar-lookup/', calendar_lookup_view, name='calendar_lookup'),
]