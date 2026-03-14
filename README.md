# Sistema Integral de Nómina (Nicaragua)
**Plataforma web desarrollada en Django para la gestión automatizada de planillas, cálculo de impuestos y generación de reportes corporativos.**

Este proyecto fue diseñado como una solución real para el departamento de Recursos Humanos de la empresa Ambiente Climatizado S.A. (ACSA), reemplazando cálculos manuales por un sistema automatizado, exacto y seguro.

## Características Principales
* **Cálculo de Impuestos Automatizado:** Integra el motor de cálculo exacto para el **INSS Laboral/Patronal** y el **IR Progresivo Anual** según las leyes de la DGI de Nicaragua, incluyendo la lógica de proyecciones para aumentos salariales.
* **Gestión Inteligente de Deudas:** Control de préstamos y adelantos con cuotas quincenales, historial de abonos y sistema de "Deducciones Activas/Inactivas".
* **Exportación Contable (Excel):** Generación de planillas legales con formato corporativo, celdas bloqueadas, fórmulas y subtotales por departamento utilizando `openpyxl`.
* **Exportación Bancaria:** Creación de archivos de texto/Excel formateados y separados en pestañas por tipo de banco (LAFISE, BAC, BANPRO) para transferencias masivas.
* **Recibos en PDF:** Generación instantánea de colillas de pago individuales en formato PDF listas para imprimir y firmar.
* **Seguridad (Nóminas Blindadas):** Sistema de "Candado" en base de datos que bloquea las nóminas antiguas para proteger el historial contable ante futuros cambios de salario.

## Tecnologías Utilizadas
* **Backend:** Python 3, Django 6.0
* **Base de Datos:** PostgreSQL (pgAdmin 4)
* **Generación de Reportes:** OpenPyXL (Excel), ReportLab / xhtml2pdf (PDF)
* **Frontend y UI:** Django Jazzmin (Panel de Administración moderno)


## Autor
**Asael Alemán** - *Ingeniero en Computación (UNI)*
* [Mi Perfil de GitHub](https://github.com/Asaelaleman2001)
