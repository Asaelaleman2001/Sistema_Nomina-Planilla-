from django.contrib import messages
from django.contrib import admin
from django.urls import reverse
from django.shortcuts import redirect
from django.utils.html import format_html
from django.db.models import Sum, Case, When, Value
from django.http import HttpResponse
from django import forms
from django.db import models
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from collections import defaultdict
from decimal import Decimal
from .models import (
    Departamento, Empleado, PagoNomina, 
    ConfiguracionNomina, RangoIR, PeriodoNomina, 
    DeduccionFija, HistorialDeduccion,
    DepreciacionExtra, GestorDepreciacion
)

# ==============================================================================
# --- NUEVO: MIXIN PARA BUSCADORES DINÁMICOS (Sin enter y sin tildes) ---
# ==============================================================================
class BuscadorDinamicoMixin:
    list_per_page = 500

    def changelist_view(self, request, extra_context=None):
        response = super().changelist_view(request, extra_context)
        if hasattr(response, 'render'):
            response.render()
            script = r"""
            <script>
                (function($) {
                    $(document).ready(function() {
                        const searchbar = document.getElementById('searchbar');
                        
                        // 1. FILTRADO EN TIEMPO REAL (Buscador)
                        if (searchbar) {
                            // Quitamos el preventDefault para que el botón "Buscar" sí funcione
                            searchbar.placeholder = "Buscar...";
                            searchbar.style.width = "350px";

                            const quitarAcentos = (str) => {
                                return str.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
                            };

                            searchbar.addEventListener('keyup', function(e) {
                                const term = quitarAcentos(e.target.value.toLowerCase());
                                const rows = document.querySelectorAll('#result_list tbody tr');

                                rows.forEach(row => {
                                    const text = quitarAcentos(row.textContent.toLowerCase());
                                    row.style.display = text.includes(term) ? '' : 'none';
                                });
                            });
                        }

                        // 2. AUTO-REFRESCO DE FILTROS LATERALES (Select2 de Jazzmin)
                        // Esto hace que al elegir "Asegurado" o "Departamento" se recargue solo
                        $('#changelist-filter select').on('change select2:select', function() {
                            const $form = $(this).closest('form');
                            if ($form.length) {
                                $form.submit();
                            } else {
                                // Si Jazzmin no tiene los filtros en un form, enviamos el principal
                                $('#changelist-form').submit();
                            }
                        });
                    });
                })(window.jQuery || window.django.jQuery);
            </script>
            """
            response.content = response.content.replace(b'</body>', script.encode() + b'</body>')
        return response
# ==============================================================================


# --- FORMULARIO DE VALIDACIÓN PARA DÍAS TRABAJADOS ---

class PagoNominaForm(forms.ModelForm):
    class Meta:
        model = PagoNomina
        fields = '__all__'
        widgets = {
            # SOLUCIÓN DE DISEÑO: Restringimos el ancho de esta caja
            'dias_trabajados': forms.NumberInput(attrs={'step': '1', 'style': 'width: 60px; text-align: center;'}),
        }

    def clean_dias_trabajados(self):
        dias = self.cleaned_data.get('dias_trabajados')
        if dias is not None and dias > 15:
            raise forms.ValidationError("¡Error en ACSA! Los días trabajados no pueden ser mayores a 15 para una quincena.")
        if dias is not None and dias < 0:
            raise forms.ValidationError("Los días trabajados no pueden ser negativos.")
        return dias

# --- ACCIÓN DE EXPORTACIÓN A EXCEL (LEGAL - CON AJUSTE PARA NO ASEGURADOS) ---
@admin.action(description="Exportar a Excel (Legal - Ordenado por Depto)")
def exportar_excel_legal(modeladmin, request, queryset):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Planilla ACSA"
    
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LEGAL
    ws.page_setup.scale = 60
    
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.75
    ws.page_margins.bottom = 0.75
    ws.page_margins.header = 0.3
    ws.page_margins.footer = 0.3

    fuente_titulo = Font(name='Arial', size=14, bold=True)
    fuente_cabecera = Font(name='Arial', size=10, bold=True, color="FFFFFF")
    fuente_depto = Font(name='Arial', size=11, bold=True) 
    
    # --- CAMBIOS DE COLOR SOLICITADOS ---
    relleno_azul = PatternFill(start_color="17365D", end_color="17365D", fill_type="solid") # Azul oscuro ACSA
    relleno_depto = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid") # Celeste visible
    
    # --- Color para el Total General (Azul Acero) ---
    relleno_total_general = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    fuente_total_general = Font(name='Arial', size=11, bold=True, color="FFFFFF")
    
    borde_fino = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    alineado_centro = Alignment(horizontal="center", vertical="center")
    alineado_derecha = Alignment(horizontal="right")

    # --- FORMATO CONTABLE (C$ Izquierda, Números Derecha, 0 como guion) ---
    formato_contable = '_-"C$"* #,##0.00_-;-"C$"* #,##0.00_-;_-"-"_-;_-@_-'

    for periodo in queryset:
        ws.append([]) 
        fila_titulo = ws.max_row + 1
        ws.merge_cells(start_row=fila_titulo, start_column=1, end_row=fila_titulo, end_column=17) # Combinar hasta Q
        cell_titulo = ws.cell(row=fila_titulo, column=1, value=f"AMBIENTE CLIMATIZADO, S.A. (ACSA) - {periodo.get_tipo_display()}")
        cell_titulo.font = fuente_titulo
        cell_titulo.alignment = alineado_centro

        ws.append([f"Periodo: {periodo}"])
        fila_periodo = ws.max_row
        ws.merge_cells(start_row=fila_periodo, start_column=1, end_row=fila_periodo, end_column=17) # Combinar hasta Q
        ws.cell(row=fila_periodo, column=1).alignment = alineado_centro
        
        ws.append([]) 

        # Lista de cabeceras guardada para usarla repetidamente (con nueva columna N°)
        cabeceras = [
            'N°', 'Cédula', 'NSS', 'Empleado', 'Cargo', 'Departamento', 'Sal. Mensual', 
            'Sal. Quincenal', 'Días Trab.', 'Ingreso Bruto', 'Deprec./Extras', 'INSS Laboral', 
            'IR Retenido', 'Deudas/Prést.', 'Neto a Recibir', 'INSS Patronal', 'INATEC'
        ]

        if periodo.tipo == 'COMPLEMENTO':
            campo_salario = '-empleado__complemento_salarial'
        else:
            campo_salario = '-empleado__salario_base'

        pagos_ordenados = periodo.pagos.select_related('empleado__departamento').annotate(
            orden_cargo=Case(
                When(empleado__departamento__nombre__icontains='Operaciones', empleado__cargo__icontains='técnic', then=Value(1)),
                When(empleado__departamento__nombre__icontains='Operaciones', empleado__cargo__icontains='auxiliar de refrigeración', then=Value(2)),
                When(empleado__departamento__nombre__icontains='Operaciones', empleado__cargo__icontains='responsable de bodega', then=Value(3)),
                When(empleado__departamento__nombre__icontains='Operaciones', empleado__cargo__icontains='responsable de herramienta', then=Value(4)),
                When(empleado__departamento__nombre__icontains='Operaciones', empleado__cargo__icontains='auxiliar de bodega', then=Value(5)),
                When(empleado__departamento__nombre__icontains='Operaciones', empleado__cargo__icontains='conductor', then=Value(6)),
                default=Value(99),
                output_field=models.IntegerField(),
            )
        ).order_by('empleado__departamento__nombre', 'orden_cargo', campo_salario, 'empleado__nombres')

        departamento_actual = None
        
        # --- Acumuladores para todas las columnas numéricas ---
        totales_periodo = {col: Decimal('0.00') for col in range(10, 18)}
        totales_depto = {col: Decimal('0.00') for col in range(10, 18)}
        contador_empleados = 0 # Inicializar contador secuencial
        
        # --- NUEVO: Acumulador especial para restar a Wald Siegfried del Total a Pagar ---
        descuento_especial_wald = Decimal('0.00')

        for pago in pagos_ordenados:
            nombre_depto = pago.empleado.departamento.nombre

            if nombre_depto != departamento_actual:
                if departamento_actual is not None:
                    # --- IMPRIMIR SUBTOTAL DEL DEPARTAMENTO ANTERIOR ---
                    subtotal_row = [''] * 17
                    subtotal_row[8] = 'Subtotales:' # Etiqueta en columna I (9)
                    for col_idx in range(10, 18):
                        subtotal_row[col_idx - 1] = totales_depto[col_idx]
                    ws.append(subtotal_row)
                    
                    fila_sub = ws.max_row
                    ws.cell(row=fila_sub, column=9).font = Font(bold=True)
                    ws.cell(row=fila_sub, column=9).alignment = alineado_derecha
                    
                    for col_idx in range(10, 18):
                        celda_sub = ws.cell(row=fila_sub, column=col_idx)
                        celda_sub.font = Font(bold=True)
                        celda_sub.number_format = formato_contable
                        celda_sub.border = borde_fino
                        celda_sub.alignment = alineado_derecha
                    
                    ws.append([]) # Fila en blanco para separar
                
                departamento_actual = nombre_depto
                totales_depto = {col: Decimal('0.00') for col in range(10, 18)} # Reiniciar subtotal
                
                # --- TÍTULO DE DEPARTAMENTO ---
                ws.append([f"Departamento de {nombre_depto}"])
                fila_depto = ws.max_row
                ws.merge_cells(start_row=fila_depto, start_column=1, end_row=fila_depto, end_column=17) # Combinar hasta Q
                
                cell_depto = ws.cell(row=fila_depto, column=1)
                cell_depto.font = fuente_depto
                cell_depto.fill = relleno_depto
                cell_depto.alignment = alineado_centro
                
                for col in range(1, 18): # Bordes hasta Q
                    ws.cell(row=fila_depto, column=col).border = borde_fino

                # --- IMPRIMIR CABECERAS DEBAJO DE CADA DEPARTAMENTO ---
                ws.append(cabeceras)
                for col in range(1, 18): # Bordes hasta Q
                    cell = ws.cell(row=ws.max_row, column=col)
                    cell.font = fuente_cabecera
                    cell.fill = relleno_azul
                    cell.alignment = alineado_centro
                    cell.border = borde_fino

            ingreso_bruto = pago.ingresos_brutos or 0
            
            # --- AJUSTE SOLICITADO: NO ASEGURADOS Y COMPLEMENTOS NO CALCULAN APORTES PATRONALES ---
            if periodo.tipo in ['COMPLEMENTO', 'NO_ASEGURADO']:
                inss_patronal = Decimal('0.00')
                inatec = Decimal('0.00')
            else:
                inss_patronal = Decimal(str(ingreso_bruto)) * Decimal('0.215')
                inatec = Decimal(str(ingreso_bruto)) * Decimal('0.02')

            base_salarial = pago.empleado.complemento_salarial if periodo.tipo == 'COMPLEMENTO' else pago.empleado.salario_base
            
            # --- NUEVO: Capturar el neto de Wald Siegfried para restarlo al final ---
            if periodo.tipo == 'ASEGURADO' and pago.empleado.cedula == '001-071083-0033H':
                descuento_especial_wald += Decimal(str(pago.neto_a_recibir or '0'))

            # --- PREPARAR Y SUMAR VALORES ---
            valores_fila = {
                10: Decimal(str(ingreso_bruto)),
                11: Decimal(str(pago.depreciacion_y_extras or 0)),
                12: Decimal(str(pago.inss_laboral or 0)),
                13: Decimal(str(pago.ir_retenido or 0)),
                14: Decimal(str(pago.otras_deducciones or 0)),
                15: Decimal(str(pago.neto_a_recibir or 0)),
                16: inss_patronal,
                17: inatec
            }
            
            for col_idx, val in valores_fila.items():
                totales_depto[col_idx] += val
                totales_periodo[col_idx] += val
                
            contador_empleados += 1 # Incrementar contador secuencial

            row = [
                contador_empleados, # Columna N°
                pago.empleado.cedula,
                pago.empleado.nss,
                f"{pago.empleado.nombres} {pago.empleado.apellidos}",
                pago.empleado.cargo,
                nombre_depto,
                base_salarial,            
                base_salarial / 2,        
                pago.dias_trabajados,
                valores_fila[10],
                valores_fila[11], 
                valores_fila[12],
                valores_fila[13],
                valores_fila[14],
                valores_fila[15],
                valores_fila[16],
                valores_fila[17]
            ]
            ws.append(row)
            
            for cell in ws[ws.max_row]:
                cell.border = borde_fino
                if cell.column == 1: # Columna N° centrada
                    cell.alignment = alineado_centro
                elif cell.column >= 7 and cell.column != 9: # Ajustar índices por columna extra
                    cell.number_format = formato_contable
                    cell.alignment = alineado_derecha
                elif cell.column == 9: # Ajustar índice por columna extra
                    cell.number_format = '0.00;-0.00;"-"'
                    cell.alignment = alineado_derecha
                else:
                    cell.alignment = Alignment(horizontal="left")

        # --- IMPRIMIR SUBTOTAL DEL ÚLTIMO DEPARTAMENTO ---
        if departamento_actual is not None:
            subtotal_row = [''] * 17
            subtotal_row[8] = 'Subtotales:'
            for col_idx in range(10, 18):
                subtotal_row[col_idx - 1] = totales_depto[col_idx]
            ws.append(subtotal_row)
            
            fila_sub = ws.max_row
            ws.cell(row=fila_sub, column=9).font = Font(bold=True)
            ws.cell(row=fila_sub, column=9).alignment = alineado_derecha
            
            for col_idx in range(10, 18):
                celda_sub = ws.cell(row=fila_sub, column=col_idx)
                celda_sub.font = Font(bold=True)
                celda_sub.number_format = formato_contable
                celda_sub.border = borde_fino
                celda_sub.alignment = alineado_derecha

        ws.append([]) 
        
        # --- IMPRIMIR TOTAL GENERAL CON FORMATO AZUL ACERO ---
        totales_row = [''] * 17
        totales_row[8] = 'Totales:' # Etiqueta en columna I (9)
        for col_idx in range(10, 18):
            totales_row[col_idx - 1] = totales_periodo[col_idx]
        ws.append(totales_row)
        
        fila_total = ws.max_row
        
        for col_idx in range(9, 18):
            celda_tot = ws.cell(row=fila_total, column=col_idx)
            celda_tot.font = fuente_total_general
            celda_tot.fill = relleno_total_general
            if col_idx == 9:
                celda_tot.alignment = alineado_derecha
            else:
                celda_tot.number_format = formato_contable
                celda_tot.border = borde_fino
                celda_tot.alignment = alineado_derecha

        # --- RESTAURADO Y MODIFICADO: EL TOTAL NETO A PAGAR AISLADO (Menos Wald) ---
        ws.append([]) 
        ws.append([]) 
        ws.append([])  
        
        totales_pagar_row = [''] * 17
        totales_pagar_row[13] = 'TOTAL A PAGAR:' # Etiqueta en columna N (14)
        
        # Le restamos el monto de Wald Siegfried al total neto a pagar
        totales_pagar_row[14] = totales_periodo[15] - descuento_especial_wald 
        ws.append(totales_pagar_row)
        
        fila_total_pagar = ws.max_row
        
        celda_etiqueta = ws.cell(row=fila_total_pagar, column=14)
        celda_etiqueta.font = Font(bold=True)
        celda_etiqueta.alignment = alineado_derecha
        
        celda_monto_total = ws.cell(row=fila_total_pagar, column=15)
        celda_monto_total.font = Font(bold=True)
        celda_monto_total.number_format = formato_contable
        celda_monto_total.border = borde_fino
        celda_monto_total.alignment = alineado_derecha

        # Guardamos la fila final de datos para que el auto-ancho NO lea las firmas
        fila_fin_datos = fila_total_pagar

        # --- SECCIÓN DE FIRMAS MÁS ABAJO Y A LA IZQUIERDA ---
        # Forzamos un salto matemático exacto para garantizar el espacio visual
        fila_firmas = fila_fin_datos + 6
        
        # Firma 1: Elaborado (Columnas 2 a 4)
        ws.merge_cells(start_row=fila_firmas, start_column=2, end_row=fila_firmas, end_column=4)
        ws.cell(row=fila_firmas, column=2, value="_________________________").alignment = alineado_centro
        ws.merge_cells(start_row=fila_firmas+1, start_column=2, end_row=fila_firmas+1, end_column=4)
        celda_firma1 = ws.cell(row=fila_firmas+1, column=2, value="Elaborado por")
        celda_firma1.alignment = alineado_centro
        celda_firma1.font = Font(bold=True)
        
        # Firma 2: Revisado (Columnas 8 a 10)
        ws.merge_cells(start_row=fila_firmas, start_column=8, end_row=fila_firmas, end_column=10)
        ws.cell(row=fila_firmas, column=8, value="_________________________").alignment = alineado_centro
        ws.merge_cells(start_row=fila_firmas+1, start_column=8, end_row=fila_firmas+1, end_column=10)
        celda_firma2 = ws.cell(row=fila_firmas+1, column=8, value="Revisado por")
        celda_firma2.alignment = alineado_centro
        celda_firma2.font = Font(bold=True)
        
        # Firma 3: Aprobado (Columnas 14 a 16)
        ws.merge_cells(start_row=fila_firmas, start_column=14, end_row=fila_firmas, end_column=16)
        ws.cell(row=fila_firmas, column=14, value="_________________________").alignment = alineado_centro
        ws.merge_cells(start_row=fila_firmas+1, start_column=14, end_row=fila_firmas+1, end_column=16)
        celda_firma3 = ws.cell(row=fila_firmas+1, column=14, value="Aprobado por")
        celda_firma3.alignment = alineado_centro
        celda_firma3.font = Font(bold=True)

    for col_idx in range(1, 18): # Auto-ancho hasta Q
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        max_length = 10 
        
        # Solo calcula el ancho hasta fila_fin_datos (ignora las firmas)
        for row_idx in range(4, fila_fin_datos + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value is not None:
                val_str = str(cell.value)
                if cell.number_format == formato_contable:
                    longitud = len(val_str) + 6 
                else:
                    longitud = len(val_str)
                
                if longitud > max_length:
                    max_length = longitud

        # Ancho especial fijo para la columna N°
        if col_idx == 1:
            ws.column_dimensions[col_letter].width = 5
        else:
            ws.column_dimensions[col_letter].width = min(max_length + 2, 40)

    response = HttpResponse(content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    response["Content-Disposition"] = 'attachment; filename="Planilla_ACSA.xlsx"'
    wb.save(response)
    return response

# --- ACCIÓN DE EXPORTACIÓN PARA BANCOS ---
@admin.action(description="Exportar Cuentas Empleados (Formato Bancos)")
def exportar_excel_bancos(modeladmin, request, queryset):
    pagos_consolidados = defaultdict(lambda: {
        'banco': '',
        'nombre': '',
        'cuenta': '',
        'monto': Decimal('0.00')
    })

    for periodo in queryset:
        for pago in periodo.pagos.select_related('empleado'):
            emp = pago.empleado
            emp_id = emp.id
            pagos_consolidados[emp_id]['banco'] = emp.banco or 'SIN BANCO'
            pagos_consolidados[emp_id]['nombre'] = f"{emp.nombres} {emp.apellidos}"
            pagos_consolidados[emp_id]['cuenta'] = emp.numero_cuenta or 'SIN CUENTA'
            pagos_consolidados[emp_id]['monto'] += pago.neto_a_recibir

    bancos_data = defaultdict(list)
    for emp_id, data in pagos_consolidados.items():
        # --- FILTRO: Solo agregar si tiene banco, cuenta y el monto es mayor a cero ---
        if data['monto'] > 0 and data['banco'] not in ['SIN BANCO', ''] and data['cuenta'] not in ['SIN CUENTA', '']:
            bancos_data[data['banco']].append(data)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    # Manejo de caso vacío para evitar errores
    if not bancos_data:
        ws = wb.create_sheet(title="Sin Datos")
        ws.append(["No hay empleados con cuenta bancaria válida en esta selección."])
    else:
        fuente_cabecera = Font(name='Arial', size=11, bold=True, color="FFFFFF")
        # --- CAMBIO: Azul oscuro Corporativo ---
        relleno_azul = PatternFill(start_color="17365D", end_color="17365D", fill_type="solid")
        borde_fino = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        # --- FORMATO CONTABLE: C$ a la izquierda, monto a la derecha ---
        formato_contable = '_-"C$"* #,##0.00_-;-"C$"* #,##0.00_-;_-"-"_-;_-@_-'

        for banco, lista_pagos in bancos_data.items():
            ws = wb.create_sheet(title=str(banco)[:31])
            ws.append(['Banco', 'Nombre', 'Número de Cuenta', 'Monto a Depositar'])
            
            for col in range(1, 5):
                cell = ws.cell(row=1, column=col)
                cell.font = fuente_cabecera
                cell.fill = relleno_azul
                cell.border = borde_fino
                cell.alignment = Alignment(horizontal="center")

            total_banco = Decimal('0.00')
            for data in lista_pagos:
                ws.append([data['banco'], data['nombre'], data['cuenta'], data['monto']])
                total_banco += data['monto']
                for cell in ws[ws.max_row]:
                    cell.border = borde_fino
                
                # Aplicar formato contable a la columna de monto
                ws.cell(row=ws.max_row, column=4).number_format = formato_contable

            ws.append(['', '', 'TOTAL', total_banco])
            ws.cell(row=ws.max_row, column=3).font = Font(bold=True)
            ws.cell(row=ws.max_row, column=4).font = Font(bold=True)
            ws.cell(row=ws.max_row, column=4).number_format = formato_contable

            for i, ancho in enumerate([15, 40, 25, 20], 1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = ancho

    response = HttpResponse(content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    response["Content-Disposition"] = 'attachment; filename="Cuentas_Empleados_ACSA.xlsx"'
    wb.save(response)
    return response

# --- NUEVAS CLASES PARA DEPRECIACIONES Y EXTRAS ---

class DepreciacionExtraInline(admin.TabularInline):
    model = DepreciacionExtra
    extra = 1
    formfield_overrides = {
        models.CharField: {'widget': forms.TextInput(attrs={'style': 'width: 350px;'})},
        models.DecimalField: {'widget': forms.NumberInput(attrs={'style': 'width: 150px;'})},
    }

# --- APLICAMOS EL MIXIN AQUÍ ---
@admin.register(GestorDepreciacion)
class GestorDepreciacionAdmin(BuscadorDinamicoMixin, admin.ModelAdmin):
    list_display = ('nombre_completo', 'cedula', 'cargo', 'total_mensual_extras')
    search_fields = ('nombres', 'apellidos', 'cedula')
    inlines = [DepreciacionExtraInline]
    
    fields = ('nombres', 'apellidos', 'cedula', 'cargo')
    readonly_fields = ('nombres', 'apellidos', 'cedula', 'cargo')

    def has_add_permission(self, request):
        return False 

    def nombre_completo(self, obj):
        return f"{obj.nombres} {obj.apellidos}"
    nombre_completo.short_description = 'Empleado'

    def total_mensual_extras(self, obj):
        total = obj.depreciaciones.aggregate(total=Sum('monto_mensual'))['total'] or 0
        return format_html('<b>C$ {}</b>', "{:,.2f}".format(total))
    total_mensual_extras.short_description = 'Total Mensual Extras'

# --- REGISTRO DEL ADMIN ---

class RangoIRInline(admin.TabularInline):
    model = RangoIR
    extra = 5

@admin.register(ConfiguracionNomina)
class ConfiguracionNominaAdmin(admin.ModelAdmin):
    inlines = [RangoIRInline]
    def has_add_permission(self, request):
        return not ConfiguracionNomina.objects.exists()

class HistorialDeduccionInline(admin.TabularInline):
    model = HistorialDeduccion
    extra = 0
    readonly_fields = ('periodo', 'monto_abonado', 'saldo_restante_despues', 'fecha_pago')
    can_delete = False
    def has_add_permission(self, request, obj=None): return False

# --- APLICAMOS EL MIXIN AQUÍ ---
@admin.register(DeduccionFija)
class DeduccionFijaAdmin(BuscadorDinamicoMixin, admin.ModelAdmin):
    list_display = ('empleado', 'tipo', 'monto_total', 'cuota_quincenal', 'saldo_pendiente', 'activa', 'ver_reporte')
    list_filter = ('tipo', 'activa')
    search_fields = ('empleado__nombres', 'empleado__apellidos')
    readonly_fields = ('saldo_pendiente',)
    inlines = [HistorialDeduccionInline]

    def ver_reporte(self, obj):
        if obj.id:
            url = reverse('imprimir_estado_cuenta', args=[obj.id])
            return format_html('<a class="button" href="{}" target="_blank" style="background-color: #6c757d; color: white; padding: 3px 8px; border-radius: 4px; font-size: 11px;">🖨️ PDF</a>', url)
        return ""
    ver_reporte.short_description = 'Estado Cuenta'

# --- APLICAMOS EL MIXIN AQUÍ ---
@admin.register(Empleado)
class EmpleadoAdmin(BuscadorDinamicoMixin, admin.ModelAdmin):
    list_display = ('nombre_completo', 'cedula', 'nss', 'cargo', 'departamento', 'activo')
    list_display_links = ('nombre_completo',) 
    list_filter = ('departamento', 'tipo_contratacion', 'activo')
    search_fields = ('nombres', 'apellidos', 'cedula', 'nss', 'cargo')
    
    # --- CAMBIO DEL CALENDARIO (SELECTORES NATIVOS) ---
    formfield_overrides = {
        models.DateField: {
            'widget': forms.DateInput(
                format='%Y-%m-%d', 
                attrs={'type': 'date', 'style': 'width: 160px; padding: 5px; border-radius: 4px; border: 1px solid #ccc;'}
            )
        },
    }

    fields = (
        'nombres', 'apellidos', 'cedula', 'nss', 
        'cargo', 'departamento', 'salario_base', 'complemento_salarial',
        'tipo_contratacion', 'banco', 'numero_cuenta', 
        'fecha_ingreso', 'activo'
    )

    def nombre_completo(self, obj):
        return f"{obj.nombres} {obj.apellidos}"
    nombre_completo.short_description = 'Empleado'
    nombre_completo.admin_order_field = 'nombres'

class PagoNominaInline(admin.TabularInline):
    model = PagoNomina
    form = PagoNominaForm
    extra = 0
    can_delete = False 
    
    # SOLUCIÓN ELIMINAR: Forzamos la desactivación de permisos de borrado
    def has_delete_permission(self, request, obj=None):
        return False
        
    fields = (
        'empleado', 'salario_mensual_base', 'salario_quincenal_estatico', 
        'dias_trabajados', 'ingreso_bruto_dias', 'ver_depreciacion', 'inss_laboral', 
        'ir_retenido', 'otras_deducciones', 'neto_a_recibir', 'ver_pdf'
    )
    
    def get_readonly_fields(self, request, obj=None):
        readonly = [
            'empleado', 'salario_mensual_base', 'salario_quincenal_estatico', 
            'ingreso_bruto_dias', 'ver_depreciacion', 'inss_laboral', 'ir_retenido', 
            'otras_deducciones', 'neto_a_recibir', 'ver_pdf'
        ]
        if obj and obj.tipo == 'COMPLEMENTO':
            readonly.append('dias_trabajados')
        return readonly

    def has_add_permission(self, request, obj=None): return False

    def salario_mensual_base(self, obj):
        if obj.periodo.tipo == 'COMPLEMENTO':
            return f"C$ {obj.empleado.complemento_salarial or 0:,.2f}"
        return f"C$ {obj.empleado.salario_base or 0:,.2f}"
    salario_mensual_base.short_description = "Salario mensual"

    def salario_quincenal_estatico(self, obj):
        if obj.periodo.tipo == 'COMPLEMENTO':
            return f"C$ {(obj.empleado.complemento_salarial or 0) / 2:,.2f}"
        return f"C$ {(obj.empleado.salario_base or 0) / 2:,.2f}"
    salario_quincenal_estatico.short_description = "Salario Quincenal"

    def ingreso_bruto_dias(self, obj):
        return f"C$ {obj.ingresos_brutos or 0:,.2f}"
    ingreso_bruto_dias.short_description = "Ingresos Brutos"

    def ver_depreciacion(self, obj):
        return f"C$ {obj.depreciacion_y_extras or 0:,.2f}"
    ver_depreciacion.short_description = "Deprec./Extras"

    def ver_pdf(self, obj):
        if obj.id:
            url = reverse('generar_recibo_pdf', args=[obj.id])
            return format_html('<a class="button" href="{}" target="_blank" style="background-color: #17a2b8; color: white; padding: 3px 8px; border-radius: 4px; font-size: 11px; text-decoration: none;">📄 Recibo</a>', url)
        return ""

@admin.register(PeriodoNomina)
class PeriodoNominaAdmin(admin.ModelAdmin):
    # --- MODIFICADO: Agregamos 'cerrado' a la lista ---
    list_display = ('__str__', 'tipo', 'fecha_creacion', 'total_neto_quincena', 'cerrado', 'boton_actualizar')
    list_filter = ('tipo', 'año', 'mes', 'quincena', 'cerrado')
    actions = [exportar_excel_legal, exportar_excel_bancos]

    class Media:
        css = {'all': ('rrhh/css/custom_admin.css',)}
        js = (
            'https://code.jquery.com/jquery-3.6.0.min.js', 
            'https://cdn.jsdelivr.net/npm/sweetalert2@11', 
            'rrhh/js/sumar_totales.js'
        )

    # =========================================================================
    # --- BOTÓN DE ACTUALIZACIÓN Y SINCRONIZACIÓN BLINDADO ---
    # =========================================================================
    def boton_actualizar(self, obj):
        from django.urls import reverse
        if obj.cerrado:
            # CORRECCIÓN: Le pasamos el texto como parámetro '{}' para que format_html funcione perfecto
            return format_html(
                '<span style="background-color: #6c757d; color: white; padding: 5px 10px; border-radius: 4px; cursor: not-allowed; font-weight: bold;">{}</span>',
                '🔒 Cerrada'
            )
        return format_html(
            '<a class="button" href="{}" style="background-color: #17365D; color: white; padding: 5px 10px; border-radius: 4px; text-decoration: none;">🔄 Actualizar Datos</a>',
            reverse('admin:actualizar-nomina', args=[obj.pk])
        )
    boton_actualizar.short_description = "Estado / Sincronizar"

    def get_urls(self):
        from django.urls import path
        urls = super().get_urls()
        custom_urls = [
            path('<path:object_id>/actualizar/', self.admin_site.admin_view(self.actualizar_nomina_view), name='actualizar-nomina'),
        ]
        return custom_urls + urls

    def actualizar_nomina_view(self, request, object_id):
        from django.contrib import messages
        from django.shortcuts import redirect
        from django.urls import reverse
        
        periodo = self.get_object(request, object_id)
        
        # --- REBOTE DE SEGURIDAD EN EL BACKEND ---
        if periodo.cerrado:
            self.message_user(request, "¡Acción Denegada! La nómina está cerrada y blindada contra modificaciones.", level=messages.ERROR)
            return redirect(reverse('admin:rrhh_periodonomina_change', args=[object_id]))
        
        # 1. Buscar empleados candidatos según el tipo de nómina
        if periodo.tipo == 'COMPLEMENTO':
            empleados_filtrados = Empleado.objects.filter(activo=True, tipo_contratacion='ASEGURADO', complemento_salarial__gt=0)
        else:
            empleados_filtrados = Empleado.objects.filter(activo=True, tipo_contratacion=periodo.tipo)
            
        empleados_faltantes = empleados_filtrados.exclude(id__in=periodo.pagos.values_list('empleado_id', flat=True))

        # --- INTELIGENCIA DE FECHAS (No traer empleados del futuro) ---
        meses_dict = {
            'ENERO': 1, 'FEBRERO': 2, 'MARZO': 3, 'ABRIL': 4, 'MAYO': 5, 'JUNIO': 6,
            'JULIO': 7, 'AGOSTO': 8, 'SEPTIEMBRE': 9, 'OCTUBRE': 10, 'NOVIEMBRE': 11, 'DICIEMBRE': 12
        }
        mes_str = str(periodo.mes).upper()
        mes_nomina = meses_dict.get(mes_str, int(periodo.mes) if mes_str.isdigit() else 12)
        anio_nomina = int(periodo.año)
        es_primera_quincena = str(periodo.quincena).startswith('1') or 'PRIMER' in str(periodo.quincena).upper()

        nuevos = 0
        for emp in empleados_faltantes:
            if emp.fecha_ingreso:
                ing_anio = emp.fecha_ingreso.year
                ing_mes = emp.fecha_ingreso.month
                ing_dia = emp.fecha_ingreso.day
                
                if ing_anio > anio_nomina:
                    continue
                if ing_anio == anio_nomina and ing_mes > mes_nomina:
                    continue
                if ing_anio == anio_nomina and ing_mes == mes_nomina and es_primera_quincena and ing_dia > 15:
                    continue
                    
            PagoNomina.objects.create(periodo=periodo, empleado=emp, dias_trabajados=15.0)
            nuevos += 1

        # 2. SINCRONIZAR DEDUCCIONES Y RECALCULAR
        for pago in periodo.pagos.all():
            emp = pago.empleado
            
            if periodo.tipo == 'COMPLEMENTO':
                pago.otras_deducciones = 0
            else:
                # Buscar sumatoria de cuotas activas para este empleado
                total_deducciones = DeduccionFija.objects.filter(
                    empleado=emp, activa=True
                ).aggregate(total=Sum('cuota_quincenal'))['total'] or 0
                
                pago.otras_deducciones = total_deducciones

                # Sincronizar también las depreciaciones/extras
                try:
                    # Traemos el monto mensual y lo dividimos en 2 para la quincena
                    total_extras_mensual = emp.depreciaciones.aggregate(total=Sum('monto_mensual'))['total'] or 0
                    pago.depreciacion_y_extras = float(total_extras_mensual) / 2
                except Exception:
                    pass
            
            pago.save() # Al guardar se recalculan los totales (Neto, IR, etc.)

        self.message_user(request, f"¡Éxito! Se agregaron {nuevos} empleados válidos y se sincronizaron las cuotas de deducciones y extras.", level=messages.SUCCESS)
        return redirect(reverse('admin:rrhh_periodonomina_change', args=[object_id]))
    # =========================================================================

    def render_change_form(self, request, context, add=False, change=False, form_url='', obj=None):
        response = super().render_change_form(request, context, add, change, form_url, obj)
        response.render()
        
        script = """
        <style>
            .inline-group { overflow-x: auto !important; max-width: 100% !important; }
            .tabular table { width: 100% !important; min-width: max-content; }
            .tabular td, .tabular th { padding: 6px 8px !important; font-size: 12px !important; white-space: nowrap !important; }
            
            /* ESTILOS DEL BUSCADOR */
            .custom-search-container { margin-bottom: 15px; padding: 10px 0; border-bottom: 1px solid #ccc; }
            #empleado-search {
                padding: 8px 12px; width: 300px; border: 1px solid #ccc; border-radius: 4px;
                font-size: 14px; background-color: #f8f9fa;
            }
            #empleado-search:focus { outline: none; border-color: #17a2b8; background-color: white; }
        </style>
        <script>
            document.addEventListener('DOMContentLoaded', function() {
                $(".errorlist, .errors, .invalid-feedback").remove();

                const limpiarDecimales = () => {
                    document.querySelectorAll('input[name$="-dias_trabajados"]').forEach(function(input) {
                        if (input.value && input.value.endsWith('.0')) {
                            input.value = input.value.replace('.0', '');
                        }
                    });
                };
                limpiarDecimales();

                // --- NUEVO: CREACIÓN DEL BUSCADOR CON JAVASCRIPT (INFALIBLE) ---
                const inlineGroup = document.querySelector('.inline-group');
                if (inlineGroup) {
                    const searchDiv = document.createElement('div');
                    searchDiv.style.marginBottom = '15px';
                    searchDiv.style.padding = '10px 0';
                    searchDiv.style.borderBottom = '1px solid #ccc';
                    searchDiv.innerHTML = '<label for="empleado-search" style="font-weight: bold; margin-right: 10px; font-size:14px;">🔍 Buscar Empleado:</label><input type="text" id="empleado-search" placeholder="Escribe un nombre o apellido..." style="padding: 8px 12px; width: 300px; border: 1px solid #ccc; border-radius: 4px; font-size: 14px;">';
                    
                    inlineGroup.parentNode.insertBefore(searchDiv, inlineGroup);

                    const searchInput = document.getElementById('empleado-search');
                    const tableRows = inlineGroup.querySelectorAll('tbody tr');
                    
                    searchInput.addEventListener('keyup', function(e) {
                        const term = e.target.value.toLowerCase();
                        tableRows.forEach(function(row) {
                            const empleadoCell = row.querySelector('td.field-empleado');
                            if (empleadoCell) {
                                const nombre = empleadoCell.textContent.toLowerCase();
                                if (nombre.includes(term)) {
                                    row.style.display = '';
                                } else {
                                    row.style.display = 'none';
                                }
                            }
                        });
                    });
                }
                // --- FIN DEL BUSCADOR ---

                const form = document.getElementById('periodonomina_form');
                if (form) {
                    form.addEventListener('submit', function(e) {
                        let errorEncontrado = false;
                        document.querySelectorAll('input[name$="-dias_trabajados"]').forEach(function(input) {
                            if (parseFloat(input.value) > 15) {
                                errorEncontrado = true;
                                input.style.backgroundColor = "#ffe6e6";
                                input.style.border = "2px solid #d33";
                            }
                        });

                        if (errorEncontrado) {
                            e.preventDefault();
                            e.stopPropagation();
                            Swal.fire({
                                icon: 'error',
                                title: 'Validación ACSA',
                                text: 'El maximo de días trabajados por quiencena es igual a 15.',
                                confirmButtonColor: '#17a2b8',
                                confirmButtonText: 'Corregir'
                            });
                        }
                    });
                }
            });
        </script>
        """
        response.content = response.content.replace(b'</body>', script.encode() + b'</body>')
        return response

    def get_readonly_fields(self, request, obj=None):
        if obj: return ('mes', 'año', 'quincena', 'tipo')
        return []

    def get_fieldsets(self, request, obj=None):
        return [(None, {'fields': ('mes', 'año', 'quincena', 'tipo', 'cerrado')})]

    def get_inlines(self, request, obj=None):
        if obj: return [PagoNominaInline]
        return []

    def total_neto_quincena(self, obj):
        total = obj.pagos.aggregate(Sum('neto_a_recibir'))['neto_a_recibir__sum'] or 0
        total_formateado = "{:,.2f}".format(total)
        return format_html('<b>C$ {}</b>', total_formateado)
    total_neto_quincena.short_description = "Total Neto"

    def save_model(self, request, obj, form, change):
        super().save_model(request, obj, form, change)
        if not change:
            if obj.tipo == 'COMPLEMENTO':
                empleados_filtrados = Empleado.objects.filter(activo=True, tipo_contratacion='ASEGURADO', complemento_salarial__gt=0)
            else:
                empleados_filtrados = Empleado.objects.filter(activo=True, tipo_contratacion=obj.tipo)
                
            for emp in empleados_filtrados:
                PagoNomina.objects.create(periodo=obj, empleado=emp, dias_trabajados=15.0)

    def response_change(self, request, obj):
        if "_continue" not in request.POST and "_addanother" not in request.POST:
            return redirect(request.path)
        return super().response_change(request, obj)

admin.site.register(Departamento)