from django.db import models
from django.db.models import Sum
from decimal import Decimal, ROUND_HALF_UP
from django.core.exceptions import ValidationError
from django.db.models.signals import pre_delete
from django.dispatch import receiver

# --- CONFIGURACIÓN ESTRUCTURAL ---

class Departamento(models.Model):
    nombre = models.CharField(max_length=100, unique=True)
    
    def __str__(self): 
        return self.nombre
    
    class Meta:
        verbose_name = "Departamento"
        verbose_name_plural = "Departamentos"

class ConfiguracionNomina(models.Model):
    nombre_config = models.CharField(max_length=50, default="Configuración Actual")
    porcentaje_inss_laboral = models.DecimalField(max_digits=5, decimal_places=2, default=7.00)
    
    class Meta:
        verbose_name = "Parámetro de Ley"
        verbose_name_plural = "Parámetros de Ley"

    def __str__(self): 
        return self.nombre_config

    def save(self, *args, **kwargs):
        if not self.pk and ConfiguracionNomina.objects.exists():
            raise ValidationError("Solo puede existir una configuración activa.")
        return super().save(*args, **kwargs)

class RangoIR(models.Model):
    configuracion = models.ForeignKey(ConfiguracionNomina, related_name='rangos_ir', on_delete=models.CASCADE)
    desde_anual = models.DecimalField("Desde (Anual)", max_digits=12, decimal_places=2)
    hasta_anual = models.DecimalField("Hasta (Anual)", max_digits=12, decimal_places=2)
    impuesto_base = models.DecimalField("Impuesto Base", max_digits=12, decimal_places=2)
    porcentaje_excedente = models.DecimalField("% Sobre Exceso", max_digits=5, decimal_places=2)
    sobre_exceso_de = models.DecimalField("Sobre exceso de", max_digits=12, decimal_places=2)

    class Meta:
        verbose_name = "Tramo de IR"
        verbose_name_plural = "Tabla de IR Progresiva (DGI)"
        ordering = ['desde_anual']

    def __str__(self):
        return f"Tramo C$ {self.desde_anual} - {self.hasta_anual}"

# --- RECURSOS HUMANOS (ACTUALIZADO PARA ACSA) ---

class Empleado(models.Model):
    OPCIONES_CONTRATACION = [('ASEGURADO', 'Asegurado'), ('NO_ASEGURADO', 'No Asegurado')]
    
    OPCIONES_BANCOS = [
        ('LAFISE', 'LAFISE'),
        ('BAC', 'BAC'),
        ('BANPRO', 'BANPRO'),
    ]
    
    nombres = models.CharField(max_length=100)
    apellidos = models.CharField(max_length=100)
    cedula = models.CharField(max_length=16, unique=True)
    
    nss = models.CharField("NSS (Seguro Social)", max_length=20, blank=True, null=True)
    numero_cuenta = models.CharField("Número de Cuenta", max_length=30, blank=True, null=True)
    
    banco = models.CharField("Banco", max_length=10, choices=OPCIONES_BANCOS, blank=True, null=True)
    
    cargo = models.CharField(max_length=100, default="Técnico", help_text="Escriba el cargo del empleado")
    departamento = models.ForeignKey(Departamento, on_delete=models.PROTECT)
    salario_base = models.DecimalField(max_digits=12, decimal_places=2, help_text="Salario MENSUAL nominal")
    
    complemento_salarial = models.DecimalField("Complemento Salarial", max_digits=12, decimal_places=2, default=0.00)
    
    tipo_contratacion = models.CharField(max_length=20, choices=OPCIONES_CONTRATACION, default='ASEGURADO')
    fecha_ingreso = models.DateField(null=True, blank=True, verbose_name="Fecha de ingreso")
    activo = models.BooleanField(default=True)

    def __str__(self): 
        return f"{self.nombres} {self.apellidos}"
    
    class Meta:
        verbose_name = "Empleado"
        verbose_name_plural = "Empleados"

# --- NUEVO: SISTEMA DE DEPRECIACIONES Y EXTRAS ---

class DepreciacionExtra(models.Model):
    empleado = models.ForeignKey(Empleado, on_delete=models.CASCADE, related_name='depreciaciones')
    descripcion = models.CharField("Descripción (Ej. Combustible, Depreciación Vehículo)", max_length=150)
    monto_mensual = models.DecimalField("Monto Mensual (C$)", max_digits=12, decimal_places=2)

    class Meta:
        verbose_name = "Detalle de Extra"
        verbose_name_plural = "Detalles de Extras"

    def __str__(self):
        return f"{self.descripcion} - C$ {self.monto_mensual}"

class GestorDepreciacion(Empleado):
    class Meta:
        proxy = True # El proxy model permite crear una vista en admin sin alterar la tabla en BD
        verbose_name = "Depreciación y Extra"
        verbose_name_plural = "Depreciaciones y Extras"

# --- SISTEMA DE DEUDAS Y PRÉSTAMOS ---

class DeduccionFija(models.Model):
    TIPOS = [
        ('TELEFONO', 'Crédito de Teléfono'),
        ('EQUIPO', 'Daño de Equipo / Herramienta'),
        ('ADELANTO', 'Adelanto de Salario'),
        ('OTRO', 'Otras Deducciones')
    ]
    empleado = models.ForeignKey(Empleado, on_delete=models.CASCADE, related_name='deudas')
    tipo = models.CharField(max_length=20, choices=TIPOS)
    monto_total = models.DecimalField("Monto Total Deuda", max_digits=12, decimal_places=2)
    cuota_quincenal = models.DecimalField("Cuota Quincenal", max_digits=12, decimal_places=2)
    saldo_pendiente = models.DecimalField(max_digits=12, decimal_places=2, editable=False)
    activa = models.BooleanField(default=True, help_text="Se descontará de la nómina mientras esté activa")

    class Meta:
        verbose_name = "Deuda / Deducción"
        verbose_name_plural = "Deducciones y Préstamos"

    def save(self, *args, **kwargs):
        if not self.pk: 
            self.saldo_pendiente = self.monto_total
        super().save(*args, **kwargs)

    def __str__(self):
        return f"{self.get_tipo_display()} - {self.empleado} (Saldo: C$ {self.saldo_pendiente})"

class HistorialDeduccion(models.Model):
    deduccion = models.ForeignKey(DeduccionFija, related_name='historial', on_delete=models.CASCADE)
    periodo = models.ForeignKey('PeriodoNomina', on_delete=models.CASCADE)
    monto_abonado = models.DecimalField(max_digits=12, decimal_places=2)
    saldo_restante_despues = models.DecimalField(max_digits=12, decimal_places=2)
    fecha_pago = models.DateTimeField(auto_now_add=True)

    class Meta:
        verbose_name = "Abono a Deuda"
        verbose_name_plural = "Historial de Abonos"
        ordering = ['-fecha_pago']

# --- PROCESAMIENTO DE NÓMINA ---

class PeriodoNomina(models.Model):
    MESES = [
        (1, 'Enero'), (2, 'Febrero'), (3, 'Marzo'), (4, 'Abril'), (5, 'Mayo'), (6, 'Junio'),
        (7, 'Julio'), (8, 'Agosto'), (9, 'Septiembre'), (10, 'Octubre'), (11, 'Noviembre'), (12, 'Diciembre')
    ]
    QUINCENAS = [(1, '1ra Quincena'), (2, '2da Quincena')]
    
    TIPO_NOMINA = [
        ('ASEGURADO', 'Nómina de Asegurados'),
        ('NO_ASEGURADO', 'Nómina de No Asegurados'),
        ('COMPLEMENTO', 'Nómina de Complemento Salarial'),
    ]

    mes = models.IntegerField(choices=MESES)
    año = models.IntegerField(default=2026)
    quincena = models.IntegerField(choices=QUINCENAS)
    tipo = models.CharField("Tipo de Nómina", max_length=20, choices=TIPO_NOMINA, default='ASEGURADO')
    fecha_creacion = models.DateField(auto_now_add=True)
    
    # --- NUEVO: CANDADO DE SEGURIDAD ---
    cerrado = models.BooleanField("🔒 Nómina Cerrada", default=False, help_text="Bloquea la nómina para que no sufra recálculos por error.")

    class Meta:
        verbose_name = "Nómina por Periodo"
        verbose_name_plural = "Nóminas por Periodo"
        unique_together = ('mes', 'año', 'quincena', 'tipo')

    def __str__(self):
        return f"{self.get_tipo_display()} - {self.get_mes_display()} {self.año} ({self.get_quincena_display()})"

class PagoNomina(models.Model):
    periodo = models.ForeignKey(PeriodoNomina, related_name='pagos', on_delete=models.CASCADE)
    empleado = models.ForeignKey(Empleado, on_delete=models.CASCADE)
    dias_trabajados = models.DecimalField(max_digits=4, decimal_places=1, default=15.0)
    
    ingresos_brutos = models.DecimalField(max_digits=12, decimal_places=2, editable=False)
    # NUEVO CAMPO: Guardará el monto calculado de las depreciaciones para la quincena
    depreciacion_y_extras = models.DecimalField("Depreciaciones/Extras", max_digits=12, decimal_places=2, default=0, editable=False)
    inss_laboral = models.DecimalField(max_digits=12, decimal_places=2, default=0, editable=False)
    ir_retenido = models.DecimalField(max_digits=12, decimal_places=2, default=0, editable=False)
    otras_deducciones = models.DecimalField("Deudas/Préstamos", max_digits=12, decimal_places=2, default=0, editable=False)
    neto_a_recibir = models.DecimalField(max_digits=12, decimal_places=2, default=0, editable=False)

    def __str__(self):
        return f"Pago {self.empleado} - {self.periodo}"
    
    def save(self, *args, **kwargs):
        # --- DEFENSA ABSOLUTA: SI ESTÁ CERRADA, NO RECALCULA NADA ---
        if self.pk and self.periodo.cerrado:
            super().save(*args, **kwargs)
            return

        if self.periodo.tipo == 'COMPLEMENTO':
            pago_oficial = PagoNomina.objects.filter(
                empleado=self.empleado,
                periodo__mes=self.periodo.mes,
                periodo__año=self.periodo.año,
                periodo__quincena=self.periodo.quincena,
                periodo__tipo='ASEGURADO'
            ).first()
            if pago_oficial:
                self.dias_trabajados = pago_oficial.dias_trabajados

        if self.periodo.tipo == 'COMPLEMENTO':
            base_calculo = self.empleado.complemento_salarial
        else:
            base_calculo = self.empleado.salario_base

        pago_por_dia = base_calculo / Decimal('30')
        self.ingresos_brutos = (pago_por_dia * Decimal(self.dias_trabajados)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)

        # --- LÓGICA DE DEPRECIACIONES ---
        # Solo calculamos y sumamos depreciación en nóminas principales, no en el complemento.
        if self.periodo.tipo in ['ASEGURADO', 'NO_ASEGURADO']:
            total_mensual_extras = self.empleado.depreciaciones.aggregate(total=Sum('monto_mensual'))['total'] or Decimal('0.00')
            pago_extra_por_dia = total_mensual_extras / Decimal('30')
            self.depreciacion_y_extras = (pago_extra_por_dia * Decimal(self.dias_trabajados)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
        else:
            self.depreciacion_y_extras = Decimal('0.00')

        config = ConfiguracionNomina.objects.first()
        porc_inss_val = config.porcentaje_inss_laboral if config else Decimal('7.00')

        if self.periodo.tipo == 'COMPLEMENTO':
            self.inss_laboral = Decimal('0.00')
            self.ir_retenido = Decimal('0.00')
        elif self.empleado.tipo_contratacion == 'ASEGURADO':
            # Los impuestos se calculan estrictamente sobre los Ingresos Brutos, la depreciación queda exenta.
            self.inss_laboral = (self.ingresos_brutos * (porc_inss_val / Decimal('100'))).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
            
            # ====================================================================
            # --- NUEVA LÓGICA DE IR (MÉTODO ACUMULADO DGI PARA AUMENTOS) ---
            # ====================================================================
            
            # 1. Obtener los acumulados reales del año hasta el mes ANTERIOR
            pagos_anteriores = PagoNomina.objects.filter(
                empleado=self.empleado,
                periodo__año=self.periodo.año,
                periodo__mes__lt=self.periodo.mes,
                periodo__tipo='ASEGURADO'
            )
            bruto_acumulado = pagos_anteriores.aggregate(Sum('ingresos_brutos'))['ingresos_brutos__sum'] or Decimal('0.00')
            inss_acumulado = pagos_anteriores.aggregate(Sum('inss_laboral'))['inss_laboral__sum'] or Decimal('0.00')
            ir_retenido_acumulado = pagos_anteriores.aggregate(Sum('ir_retenido'))['ir_retenido__sum'] or Decimal('0.00')

            neto_acumulado_anterior = bruto_acumulado - inss_acumulado

            # 2. Estimación base de este mes (Salario actual)
            inss_mensual_estimado = self.empleado.salario_base * (porc_inss_val / Decimal('100'))
            salario_neto_mensual = self.empleado.salario_base - inss_mensual_estimado

            # 3. Calcular meses restantes (incluyendo el mes actual)
            meses_restantes = Decimal(str(13 - self.periodo.mes))
            proyeccion_futura = salario_neto_mensual * meses_restantes

            # 4. Proyección Anual Neta Exacta (Pasado real + Futuro proyectado)
            proyeccion_anual_neta = neto_acumulado_anterior + proyeccion_futura

            # 5. Buscar en la tabla de rangos progresiva
            rango = RangoIR.objects.filter(desde_anual__lte=proyeccion_anual_neta, hasta_anual__gte=proyeccion_anual_neta).first()

            if rango and proyeccion_anual_neta > Decimal('100000'):
                exceso = proyeccion_anual_neta - rango.sobre_exceso_de
                impuesto_anual_total = (exceso * (rango.porcentaje_excedente / Decimal('100'))) + rango.impuesto_base
                
                # 6. Restar lo que ya pagó de IR con su salario viejo
                ir_anual_restante = impuesto_anual_total - ir_retenido_acumulado
                if ir_anual_restante < 0:
                    ir_anual_restante = Decimal('0.00')
                    
                # 7. Dividir el resto entre las quincenas que quedan del año
                ir_mensual = ir_anual_restante / meses_restantes
                ir_quincena_completa = ir_mensual / Decimal('2')
                
                self.ir_retenido = (ir_quincena_completa * (Decimal(self.dias_trabajados) / Decimal('15'))).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
            else:
                self.ir_retenido = Decimal('0.00')
            # ====================================================================

        else:
            self.inss_laboral = Decimal('0.00')
            self.ir_retenido = Decimal('0.00')

        # --- NUEVA LÓGICA INTELIGENTE DE DEDUCCIONES ---
        total_deudas_quincena = Decimal('0.00')
        
        # 1. Recuperamos los abonos que YA se habían cobrado en este periodo (para no perderlos)
        if self.pk:
            total_deudas_quincena = HistorialDeduccion.objects.filter(
                deduccion__empleado=self.empleado, 
                periodo=self.periodo
            ).aggregate(Sum('monto_abonado'))['monto_abonado__sum'] or Decimal('0.00')

        # 2. Buscamos deudas NUEVAS que no se le hayan cobrado todavía en este periodo
        if self.periodo.tipo != 'COMPLEMENTO':
            deudas_pendientes = DeduccionFija.objects.filter(
                empleado=self.empleado, 
                activa=True, 
                saldo_pendiente__gt=0
            ).exclude(historial__periodo=self.periodo)

            for deuda in deudas_pendientes:
                cuota_a_cobrar = min(deuda.cuota_quincenal, deuda.saldo_pendiente)
                total_deudas_quincena += cuota_a_cobrar
                
                # Descontamos del saldo pendiente general de la deuda
                deuda.saldo_pendiente -= cuota_a_cobrar
                if deuda.saldo_pendiente <= 0:
                    deuda.activa = False
                deuda.save()

                # Registramos en el historial que ya se le cobró esta quincena
                HistorialDeduccion.objects.create(
                    deduccion=deuda,
                    periodo=self.periodo,
                    monto_abonado=cuota_a_cobrar,
                    saldo_restante_despues=deuda.saldo_pendiente
                )

        self.otras_deducciones = total_deudas_quincena
        
        # --- AQUÍ SE SUMA EL EXTRA AL NETO A RECIBIR ---
        self.neto_a_recibir = self.ingresos_brutos + self.depreciacion_y_extras - self.inss_laboral - self.ir_retenido - self.otras_deducciones
        
        super().save(*args, **kwargs)

        if self.periodo.tipo == 'ASEGURADO':
            pago_complemento = PagoNomina.objects.filter(
                empleado=self.empleado,
                periodo__mes=self.periodo.mes,
                periodo__año=self.periodo.año,
                periodo__quincena=self.periodo.quincena,
                periodo__tipo='COMPLEMENTO'
            ).first()
            
            if pago_complemento and pago_complemento.dias_trabajados != self.dias_trabajados:
                pago_complemento.dias_trabajados = self.dias_trabajados
                pago_complemento.save()

@receiver(pre_delete, sender=PagoNomina)
def restaurar_saldo_deuda_al_borrar_pago(sender, instance, **kwargs):
    """
    Si se borra un PagoNomina, buscamos los abonos realizados en ese periodo
    y devolvemos el dinero al saldo pendiente de la deuda.
    """
    # Buscamos los registros en el historial vinculados a este empleado y este periodo
    abonos = HistorialDeduccion.objects.filter(
        deduccion__empleado=instance.empleado,
        periodo=instance.periodo
    )
    
    for abono in abonos:
        deuda = abono.deduccion
        # Devolvemos el dinero al saldo pendiente
        deuda.saldo_pendiente += abono.monto_abonado
        deuda.save()
        
    # El historial se borrará automáticamente por el CASCADE, 
    # pero ahora el saldo de la deuda ya está corregido.