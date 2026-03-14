from django.urls import path
from . import views

urlpatterns = [
    # Ruta para los recibos de pago individuales (PDF)
    path('recibo/<int:pago_id>/', views.generar_recibo_pdf, name='generar_recibo_pdf'),
    
    # Ruta para el estado de cuenta de deudas (PDF)
    path('deuda/estado-cuenta/<int:deuda_id>/', views.imprimir_estado_cuenta, name='imprimir_estado_cuenta'),
    
    # Reporte general y Dashboard
    path('exportar/excel/', views.exportar_nomina_excel, name='exportar_nomina_excel'),
    path('dashboard/', views.dashboard, name='dashboard'),
]