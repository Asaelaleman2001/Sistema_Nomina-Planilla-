from django.shortcuts import render, get_object_or_404
from django.http import HttpResponse
from .models import PagoNomina, Empleado, Departamento, PeriodoNomina, DeduccionFija, HistorialDeduccion
from django.template.loader import get_template
from django.db.models import Sum
from xhtml2pdf import pisa
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
import io

# Para el Estado de Cuenta profesional
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import LETTER
from reportlab.lib import colors

# --- OPCIÓN 1: GENERAR RECIBO PDF (Individual) ---
def generar_recibo_pdf(request, pago_id):
    # 1. Obtenemos el pago
    pago = get_object_or_404(PagoNomina, id=pago_id)
    
    # 2. BUSQUEDA DIRECTA: 
    # En lugar de buscar en el historial, buscamos la deuda activa del empleado
    deuda_activa = DeduccionFija.objects.filter(
        empleado=pago.empleado, 
        activa=True
    ).first()

    # 3. Extraemos el tipo de deuda. Si no hay deuda activa, ponemos "Otras"
    tipo_deuda = deuda_activa.get_tipo_display() if deuda_activa else "Deducciones"
    
    context = {
        'pago': pago,
        'tipo_deuda': tipo_deuda  # Esta es la variable que usaremos en el HTML
    }
    
    template_path = 'rrhh/recibo_pdf.html'
    response = HttpResponse(content_type='application/pdf')
    response['Content-Disposition'] = f'inline; filename="Recibo_{pago.empleado.cedula}.pdf"'
    
    template = get_template(template_path)
    html = template.render(context)
    pisa_status = pisa.CreatePDF(html, dest=response)
    
    if pisa_status.err:
       return HttpResponse('Error al generar PDF', status=500)
    return response

# --- OPCIÓN: ESTADO DE CUENTA DETALLADO (ReportLab) ---
def imprimir_estado_cuenta(request, deuda_id):
    deuda = get_object_or_404(DeduccionFija, id=deuda_id)
    response = HttpResponse(content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="Estado_Cuenta_{deuda.empleado.apellidos}.pdf"'

    buffer = io.BytesIO()
    p = canvas.Canvas(buffer, pagesize=LETTER)
    
    # Encabezado ACSA
    p.setFont("Helvetica-Bold", 16)
    p.drawCentredString(300, 750, "AMBIENTE CLIMATIZADO, S.A. (ACSA)")
    p.setFont("Helvetica", 12)
    p.drawCentredString(300, 730, "Estado de Cuenta de Préstamos y Deducciones")
    
    # Datos Generales
    p.line(50, 715, 550, 715)
    p.setFont("Helvetica-Bold", 10)
    p.drawString(50, 695, f"EMPLEADO: {deuda.empleado.nombres} {deuda.empleado.apellidos}")
    p.drawString(50, 680, f"CÉDULA: {deuda.empleado.cedula}")
    p.drawString(50, 665, f"TIPO DE DEUDA: {deuda.get_tipo_display()}")
    
    p.drawString(350, 695, f"MONTO INICIAL: C$ {deuda.monto_total:,.2f}")
    p.drawString(350, 680, f"CUOTA Q.: C$ {deuda.cuota_quincenal:,.2f}")
    p.setFont("Helvetica-Bold", 12)
    p.drawString(350, 660, f"SALDO ACTUAL: C$ {deuda.saldo_pendiente:,.2f}")
    
    # Tabla de Historial
    p.setFont("Helvetica-Bold", 11)
    p.drawString(50, 620, "DETALLE DE ABONOS REALIZADOS:")
    
    y = 600
    p.setFont("Helvetica-Bold", 10)
    p.drawString(60, y, "Fecha Abono")
    p.drawString(160, y, "Periodo de Nómina")
    p.drawString(380, y, "Monto Abonado")
    p.drawString(480, y, "Saldo Restante")
    
    p.line(50, y-5, 550, y-5)
    
    p.setFont("Helvetica", 10)
    historial = deuda.historial.all().order_by('fecha_pago')
    
    for abono in historial:
        y -= 20
        if y < 100:
            p.showPage()
            y = 750
        
        p.drawString(60, y, abono.fecha_pago.strftime("%d/%m/%Y"))
        p.drawString(160, y, str(abono.periodo)[:40])
        p.drawString(380, y, f"C$ {abono.monto_abonado:,.2f}")
        p.drawString(480, y, f"C$ {abono.saldo_restante_despues:,.2f}")

    # Pie de página
    p.line(50, 150, 200, 150)
    p.drawString(70, 135, "Firma Empleado")
    p.line(380, 150, 530, 150)
    p.drawString(410, 135, "Recursos Humanos")

    p.showPage()
    p.save()
    
    pdf = buffer.getvalue()
    buffer.close()
    response.write(pdf)
    return response

# --- OPCIÓN 2: EXPORTAR EXCEL (Reporte General) ---
def exportar_nomina_excel(request):
    wb = Workbook()
    ws = wb.active
    ws.title = "Nomina ACSA"

    ws.append(['AMBIENTE CLIMATIZADO, S.A. (ACSA)'])
    ws.append(['REPORTE GENERAL DE NÓMINA'])
    ws.append([])
    headers = ['Periodo', 'Empleado', 'Cédula', 'Ingreso Bruto', 'INSS Laboral', 'IR Retenido', 'Neto a Recibir']
    ws.append(headers)

    for cell in ws[4]:
        cell.font = Font(bold=True)

    pagos = PagoNomina.objects.all().order_by('-periodo__fecha_creacion')
    for p in pagos:
        ws.append([
            str(p.periodo),
            f"{p.empleado.nombres} {p.empleado.apellidos}",
            p.empleado.cedula,
            p.ingresos_brutos,
            p.inss_laboral,
            p.ir_retenido,
            p.neto_a_recibir
        ])

    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = 'attachment; filename="Nomina_ACSA.xlsx"'
    wb.save(response)
    return response

# --- OPCIÓN 3: DASHBOARD ---
def dashboard(request):
    total_empleados = Empleado.objects.filter(activo=True).count()
    total_historico = PagoNomina.objects.aggregate(Sum('neto_a_recibir'))['neto_a_recibir__sum'] or 0
    
    # Traemos los últimos 5 periodos creados
    periodos = PeriodoNomina.objects.all().order_by('-fecha_creacion')[:5]
    
    for p in periodos:
        # Calculamos totales por cada periodo de forma dinámica
        p.total_quincena = p.pagos.aggregate(Sum('neto_a_recibir'))['neto_a_recibir__sum'] or 0
        p.cantidad_empleados = p.pagos.count()

    context = {
        'total_empleados': total_empleados,
        'total_nomina': total_historico,
        'ultimos_periodos': periodos,
    }
    return render(request, 'rrhh/dashboard.html', context)