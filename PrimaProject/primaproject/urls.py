"""
URL configuration for primaproject project.

The `urlpatterns` list routes URLs to views. For more information please see:
    https://docs.djangoproject.com/en/5.2/topics/http/urls/
Examples:
Function views
    1. Add an import:  from my_app import views
    2. Add a URL to urlpatterns:  path('', views.home, name='home')
Class-based views
    1. Add an import:  from other_app.views import Home
    2. Add a URL to urlpatterns:  path('', Home.as_view(), name='home')
Including another URLconf
    1. Import the include() function: from django.urls import include, path
    2. Add a URL to urlpatterns:  path('blog/', include('blog.urls'))
"""
from django.contrib import admin
from django.urls import path

from prima import views
from prima.views.history import history
from prima.views.menu import menu
from prima.views.upload_file import upload_file
from prima.views.process_file import process_file_view

urlpatterns = [
    path("admin/", admin.site.urls),
    path("", menu, name="menu"),
    path("upload/", upload_file, name="upload"),
    path("process/<int:execution_id>/", process_file_view, name="process_file"),
    path("history/", history, name="history"),
]
