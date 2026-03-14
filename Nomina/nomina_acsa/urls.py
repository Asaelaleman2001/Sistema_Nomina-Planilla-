"""
URL configuration for nomina_acsa project.

The `urlpatterns` list routes URLs to views. For more information please see:
    https://docs.djangoproject.com/en/6.0/topics/http/urls/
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
from django.urls import path, include
from rrhh import views # Importamos todas las vistas de la app rrhh

urlpatterns = [
    # Panel de Administración de Django
    path('admin/', admin.site.urls),

    # OPCIÓN 3: El Dashboard (Página principal al entrar a la IP)
    path('', views.dashboard, name='dashboard'),

    # OPCIÓN 1: Generar el PDF del recibo
    path('recibo/<int:pago_id>/', views.generar_recibo_pdf, name='generar_recibo_pdf'),

    # OPCIÓN 2: Exportar la nómina completa a Excel
    path('exportar-excel/', views.exportar_nomina_excel, name='exportar_excel'),

    path('admin/', admin.site.urls),
    # Esta línea conecta tu app rrhh con el resto del sistema
    path('', include('rrhh.urls')),
]
