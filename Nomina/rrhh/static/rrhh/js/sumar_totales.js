(function($) {
    $(document).ready(function() {
        
        // 1. INYECTAR CSS A LA FUERZA (Para vencer la caché del navegador)
        $('#css-acsa-forzado').remove(); // Evitar duplicados
        $('head').append(`
            <style id="css-acsa-forzado">
                /* Alinear TODA la tabla a la izquierda (cabeceras y datos) */
                #pagonomina_set-group .tabular th { text-align: left !important; }
                #pagonomina_set-group .tabular td { text-align: left !important; vertical-align: middle !important; }
                
                /* Forzar los textos internos que Jazzmin esconde en etiquetas <p> o <input> */
                #pagonomina_set-group .tabular td p { text-align: left !important; margin: 0 !important; width: 100% !important; }
                #pagonomina_set-group .tabular td input { text-align: left !important; }
                
                /* EXCEPCIÓN: El botón de "Recibo" (última columna) lo mantenemos al centro */
                #pagonomina_set-group .tabular th:last-child { text-align: center !important; }
                #pagonomina_set-group .tabular td:last-child { text-align: center !important; }
                #pagonomina_set-group .tabular td:last-child p { text-align: center !important; }
            </style>
        `);

        // 2. CALCULAR Y DIBUJAR LA FILA
        function inyectarTotal() {
            let total = 0;
            // Sumar los valores
            $('.field-neto_a_recibir').each(function() {
                let txt = $(this).text().replace('C$', '').replace(/,/g, '').trim();
                let num = parseFloat(txt);
                if (!isNaN(num)) total += num;
            });

            // Borrar si ya existía para no duplicar
            $('#fila-total-acsa').remove();

            if (total > 0) {
                let totalFormateado = "C$ " + total.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2});

                // colspan="8" deja el texto en Deudas y el monto en Neto a Recibir
                let fila = `
                    <tr id="fila-total-acsa" style="background-color: #f8f9fa !important; border-top: 2px solid #dee2e6;">
                        <td colspan="9"></td>
                        <td style="text-align: left !important; padding: 12px 8px !important; vertical-align: middle !important; font-weight: bold; font-size: 13px;">
                            Total Neto:
                        </td>
                        <td style="color: #17a2b8; font-size: 14px; font-weight: bold; padding: 12px 8px !important; text-align: left !important; vertical-align: middle !important;">
                            ${totalFormateado}
                        </td>
                        <td></td> 
                    </tr>`;

                $('.inline-group table tbody').append(fila);
            }
        }

        // Ejecutar con retraso seguro para que Jazzmin no nos gane
        setTimeout(inyectarTotal, 500);
        setTimeout(inyectarTotal, 1500);
    });
})(django.jQuery);