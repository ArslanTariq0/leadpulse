from django.urls import path
from . import views

urlpatterns = [
    path("",                          views.index,         name="index"),
    path("start/",                    views.start_scrape,  name="start_scrape"),
    path("cancel/<str:job_id>/",      views.cancel_scrape, name="cancel_scrape"),
    path("stream/<str:job_id>/",      views.stream_logs,   name="stream_logs"),
    path("download/<str:filename>/",  views.download_file, name="download_file"),
]
