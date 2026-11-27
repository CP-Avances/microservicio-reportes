package com.casapazmino.microservicio_reportes.service;

import com.casapazmino.microservicio_reportes.model.NovedadesTimbres.*;
import com.casapazmino.microservicio_reportes.util.ConfiguracionPaginaPDF;
import com.casapazmino.microservicio_reportes.util.ReporteUtil;
import com.casapazmino.microservicio_reportes.util.ReportBuildException;

import com.casapazmino.microservicio_reportes.util.ConfiguracionExcel;
import com.casapazmino.microservicio_reportes.util.UtilExcel;

import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CreationHelper;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Hyperlink;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import org.openpdf.text.*;
import org.openpdf.text.pdf.*;
import org.springframework.stereotype.Service;

import java.awt.Color;
import java.io.ByteArrayOutputStream;
import java.util.Collections;
import java.util.List;

@Service
public class ReporteNovedadesTimbresService {

        public byte[] generarReportePDF(
                        ReporteNovedadesTimbresRequest request) {

                final String estadoUsuarios = Integer.valueOf(1).equals(
                                request.getOpcionBusqueda())
                                                ? "ACTIVOS"
                                                : "INACTIVOS";

                final String TITULO = "NOVEDADES DE TIMBRES - " +
                                estadoUsuarios;

                final String PERIODO = request.getPeriodo() == null
                                ? ""
                                : "PERIODO DEL: " +
                                                safe(
                                                                request
                                                                                .getPeriodo()
                                                                                .getInicio())
                                                +
                                                " AL " +
                                                safe(
                                                                request
                                                                                .getPeriodo()
                                                                                .getFin());

                final float[] WIDTHS_TITULO = {
                                8f,
                                2f
                };

                final float[] WIDTHS_INFO = {
                                4f,
                                4f,
                                4f
                };

                /*
                 * Columnas físicas:
                 *
                 * 1 N°
                 * 2 Fecha
                 * 3 Hora
                 * 4 Reloj
                 * 5 Origen
                 * 6 Autenticación
                 * 7 Acción
                 * 8 Novedad
                 * 9 Observación
                 * 10 Novedades generales
                 * 11 Ubicación
                 * 12 Imagen
                 */
                final float[] WIDTHS_TIMBRES = {
                                0.45f, // N°
                                1.15f, // Fecha
                                0.85f, // Hora
                                1.00f, // Reloj
                                1.10f, // Origen
                                1.35f, // Autenticación
                                1.00f, // Acción
                                1.50f, // Novedad
                                1.60f, // Observación
                                1.60f, // Novedades generales
                                1.10f, // Ubicación
                                0.90f // Imagen
                };

                Document document = null;
                PdfWriter writer = null;
                ByteArrayOutputStream baos = null;

                try {

                        baos = new ByteArrayOutputStream();

                        document = new Document(
                                        PageSize.A4.rotate(),
                                        30,
                                        30,
                                        30,
                                        50);

                        writer = PdfWriter.getInstance(
                                        document,
                                        baos);

                        writer.setPageEvent(
                                        new ConfiguracionPaginaPDF(
                                                        request.getUsuario(),
                                                        request.getFraseMarcaAgua(),
                                                        request.getColorPrincipal()));

                        document.open();

                        Image logo = ReporteUtil.obtenerLogo(
                                        request.getLogoBase64());

                        if (logo != null) {
                                document.add(logo);
                        }

                        document.add(
                                        ReporteUtil.crearTituloEmpresa(
                                                        safe(
                                                                        request.getEmpresa())));

                        document.add(
                                        ReporteUtil.crearTituloReporte(
                                                        TITULO));

                        if (!PERIODO.isBlank()) {
                                document.add(
                                                ReporteUtil.crearTituloPeriodo(
                                                                PERIODO));
                        }

                        Color colorPrincipal = ReporteUtil.convertirHexAColor(
                                        request.getColorPrincipal());

                        Color colorSecundario = ReporteUtil.convertirHexAColor(
                                        request.getColorSecundario());

                        Color zebraColor = ReporteUtil.colorZebraClaro();

                        int totalRegistros = contarRegistrosTotales(
                                        request);

                        /*
                         * ==================================================
                         * CABECERA LISTA EMPLEADOS
                         * ==================================================
                         */

                        PdfPTable tituloTabla = new PdfPTable(2);

                        tituloTabla.setWidthPercentage(
                                        100);

                        tituloTabla.setWidths(
                                        WIDTHS_TITULO);

                        tituloTabla.setSpacingAfter(
                                        10f);

                        PdfPCell celdaTitulo = new PdfPCell(
                                        new Phrase(
                                                        "LISTA EMPLEADOS",
                                                        ReporteUtil
                                                                        .fuenteEncabezadoTablaData()));

                        celdaTitulo.setBackgroundColor(
                                        colorSecundario);

                        celdaTitulo.setPadding(5f);

                        celdaTitulo.setBorder(
                                        Rectangle.TOP |
                                                        Rectangle.BOTTOM |
                                                        Rectangle.LEFT);

                        tituloTabla.addCell(
                                        celdaTitulo);

                        PdfPCell celdaContador = new PdfPCell(
                                        new Phrase(
                                                        "N° Registros: " +
                                                                        totalRegistros,
                                                        ReporteUtil
                                                                        .fuenteEncabezadoTablaData()));

                        celdaContador.setBackgroundColor(
                                        colorSecundario);

                        celdaContador.setHorizontalAlignment(
                                        Element.ALIGN_RIGHT);

                        celdaContador.setVerticalAlignment(
                                        Element.ALIGN_MIDDLE);

                        celdaContador.setPadding(5f);

                        celdaContador.setBorder(
                                        Rectangle.TOP |
                                                        Rectangle.BOTTOM |
                                                        Rectangle.RIGHT);

                        tituloTabla.addCell(
                                        celdaContador);

                        document.add(
                                        tituloTabla);

                        /*
                         * ==================================================
                         * EMPLEADOS
                         * ==================================================
                         */

                        if (request.getDatos() != null) {

                                for (DatoGrupoDTO grupo : request.getDatos()) {

                                        if (grupo == null ||
                                                        grupo.getEmpleados() == null) {
                                                continue;
                                        }

                                        for (EmpleadoDTO emp : grupo.getEmpleados()) {

                                                if (emp == null) {
                                                        continue;
                                                }

                                                String nombreCompleto = (safe(
                                                                emp.getApellido()) +
                                                                " " +
                                                                safe(
                                                                                emp.getNombre()))
                                                                .trim();

                                                /*
                                                 * ==========================================
                                                 * INFORMACIÓN DEL EMPLEADO
                                                 * ==========================================
                                                 */

                                                PdfPTable infoEmpleado = new PdfPTable(3);

                                                infoEmpleado.setWidthPercentage(
                                                                100);

                                                infoEmpleado.setWidths(
                                                                WIDTHS_INFO);

                                                infoEmpleado.addCell(
                                                                ReporteUtil.celdaInfoMixta(
                                                                                "EMPLEADO:",
                                                                                nombreCompleto,
                                                                                zebraColor));

                                                infoEmpleado.addCell(
                                                                ReporteUtil.celdaInfoMixta(
                                                                                "C.C.:",
                                                                                safe(
                                                                                                emp
                                                                                                                .getIdentificacion()),
                                                                                zebraColor));

                                                infoEmpleado.addCell(
                                                                ReporteUtil.celdaInfoMixta(
                                                                                "COD:",
                                                                                safe(
                                                                                                emp.getCodigo()),
                                                                                zebraColor));

                                                infoEmpleado.addCell(
                                                                ReporteUtil.celdaInfoMixta(
                                                                                "RÉGIMEN LABORAL:",
                                                                                safe(
                                                                                                emp.getRegimen()),
                                                                                zebraColor));

                                                infoEmpleado.addCell(
                                                                ReporteUtil.celdaInfoMixta(
                                                                                "DEPARTAMENTO:",
                                                                                safe(
                                                                                                emp
                                                                                                                .getDepartamento()),
                                                                                zebraColor));

                                                infoEmpleado.addCell(
                                                                ReporteUtil.celdaInfoMixta(
                                                                                "CARGO:",
                                                                                safe(
                                                                                                emp.getCargo()),
                                                                                zebraColor));

                                                infoEmpleado.addCell(
                                                                ReporteUtil.celdaInfoMixta(
                                                                                "CIUDAD:",
                                                                                safe(
                                                                                                emp.getCiudad()),
                                                                                zebraColor));

                                                infoEmpleado.addCell(
                                                                ReporteUtil.celdaInfoMixta(
                                                                                "SUCURSAL:",
                                                                                safe(
                                                                                                emp.getSucursal()),
                                                                                zebraColor));

                                                infoEmpleado.addCell(
                                                                ReporteUtil.celdaInfoMixta(
                                                                                "ROL:",
                                                                                safe(
                                                                                                emp.getRol()),
                                                                                zebraColor));

                                                PdfPTable contenedorInfo = new PdfPTable(1);

                                                contenedorInfo
                                                                .setWidthPercentage(
                                                                                100);

                                                PdfPCell celdaContenedora = new PdfPCell(
                                                                infoEmpleado);

                                                celdaContenedora.setPadding(
                                                                0);

                                                celdaContenedora.setBorder(
                                                                Rectangle.BOX);

                                                contenedorInfo.addCell(
                                                                celdaContenedora);

                                                document.add(
                                                                contenedorInfo);

                                                /*
                                                 * ==========================================
                                                 * TABLA DE NOVEDADES
                                                 * ==========================================
                                                 */

                                                final int columnas = 12;

                                                PdfPTable tablaTimbres = new PdfPTable(
                                                                columnas);

                                                tablaTimbres
                                                                .setWidthPercentage(
                                                                                100);

                                                tablaTimbres
                                                                .setSpacingBefore(
                                                                                5f);

                                                tablaTimbres.setWidths(
                                                                WIDTHS_TIMBRES);

                                                /*
                                                 * ==========================================
                                                 * PRIMER NIVEL DE ENCABEZADOS
                                                 * ==========================================
                                                 */

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "N°",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "TIMBRE",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                1,
                                                                                2));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "RELOJ",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "ORIGEN",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "AUTENTICACIÓN",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "ACCIÓN",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "NOVEDAD",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "OBSERVACIÓN",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "DETALLE DE CAMBIOS",
                                                                                ReporteUtil.fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "UBICACIÓN",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "IMAGEN",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal,
                                                                                2,
                                                                                1));

                                                /*
                                                 * ==========================================
                                                 * SEGUNDO NIVEL: TIMBRE
                                                 * ==========================================
                                                 */

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "FECHA",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal));

                                                tablaTimbres.addCell(
                                                                ReporteUtil.crearCelda(
                                                                                "HORA",
                                                                                ReporteUtil
                                                                                                .fuenteEncabezadoTablaData(),
                                                                                colorPrincipal));

                                                tablaTimbres.setHeaderRows(
                                                                2);

                                                /*
                                                 * ==========================================
                                                 * REGISTROS
                                                 * ==========================================
                                                 */

                                                List<TimbreDTO> timbres = emp.getTimbres() == null
                                                                ? Collections.emptyList()
                                                                : emp.getTimbres();

                                                int contadorLocal = 1;

                                                for (TimbreDTO timbre : timbres) {

                                                        if (timbre == null) {
                                                                continue;
                                                        }

                                                        Color fondo = contadorLocal % 2 == 0
                                                                        ? zebraColor
                                                                        : Color.WHITE;

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        String.valueOf(
                                                                                                        contadorLocal),
                                                                                        ReporteUtil
                                                                                                        .fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        formatearFechaSegura(
                                                                                                        timbre
                                                                                                                        .getFechaServidor()),
                                                                                        ReporteUtil
                                                                                                        .fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        safe(
                                                                                                        timbre
                                                                                                                        .getHoraServidor()),
                                                                                        ReporteUtil
                                                                                                        .fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        safe(
                                                                                                        timbre
                                                                                                                        .getId_reloj()),
                                                                                        ReporteUtil
                                                                                                        .fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        safe(
                                                                                                        timbre
                                                                                                                        .getOrigen()),
                                                                                        ReporteUtil
                                                                                                        .fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        formatearAutenticacion(
                                                                                                        timbre
                                                                                                                        .getTipoAutenticacion()),
                                                                                        ReporteUtil
                                                                                                        .fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        mapAccion(
                                                                                                        safe(
                                                                                                                        timbre
                                                                                                                                        .getAccion())),
                                                                                        ReporteUtil
                                                                                                        .fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        safe(
                                                                                                        timbre
                                                                                                                        .getNovedad()),
                                                                                        ReporteUtil
                                                                                                        .fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        safe(timbre.getObservacion()),
                                                                                        ReporteUtil.fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        ReporteUtil.crearCelda(
                                                                                        safe(timbre.getNovedadesGenerales()),
                                                                                        ReporteUtil.fuenteTablaData(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        crearCeldaUbicacionPDF(
                                                                                        timbre.getLatitud(),
                                                                                        timbre.getLongitud(),
                                                                                        fondo));

                                                        tablaTimbres.addCell(
                                                                        crearCeldaImagenPDF(
                                                                                        timbre
                                                                                                        .getImagenUrl(),
                                                                                        fondo));

                                                        contadorLocal++;
                                                }

                                                /*
                                                 * ==========================================
                                                 * EMPLEADO SIN REGISTROS
                                                 * ==========================================
                                                 */

                                                if (contadorLocal == 1) {

                                                        PdfPCell sinRegistros = new PdfPCell(
                                                                        new Phrase(
                                                                                        "SIN REGISTROS",
                                                                                        ReporteUtil
                                                                                                        .fuenteTablaData()));

                                                        sinRegistros.setColspan(
                                                                        columnas);

                                                        sinRegistros
                                                                        .setHorizontalAlignment(
                                                                                        Element.ALIGN_CENTER);

                                                        sinRegistros
                                                                        .setVerticalAlignment(
                                                                                        Element.ALIGN_MIDDLE);

                                                        sinRegistros.setBackgroundColor(
                                                                        Color.WHITE);

                                                        sinRegistros.setPadding(
                                                                        6f);

                                                        tablaTimbres.addCell(
                                                                        sinRegistros);
                                                }

                                                tablaTimbres.setSpacingAfter(
                                                                10f);

                                                document.add(
                                                                tablaTimbres);
                                        }
                                }
                        }

                        document.close();

                        return baos.toByteArray();

                } catch (IllegalArgumentException e) {

                        throw e;

                } catch (Exception e) {

                        throw new ReportBuildException(
                                        "No se pudo generar ReporteNovedadesTimbres.pdf",
                                        e);

                } finally {

                        if (document != null &&
                                        document.isOpen()) {

                                try {
                                        document.close();
                                } catch (Exception ignore) {
                                }
                        }

                        if (writer != null) {

                                try {
                                        writer.close();
                                } catch (Exception ignore) {
                                }
                        }

                        if (baos != null) {

                                try {
                                        baos.close();
                                } catch (Exception ignore) {
                                }
                        }
                }
        }

        public byte[] generarReporteXLSX(
                        ReporteNovedadesTimbresRequest request) {

                final String NOMBRE_HOJA = "Novedades Timbres";
                final int FILA_ENCABEZADO = 5;

                try (
                                XSSFWorkbook libro = new XSSFWorkbook();
                                ByteArrayOutputStream baos = new ByteArrayOutputStream()) {

                        XSSFSheet hoja = libro.createSheet(NOMBRE_HOJA);

                        hoja.createFreezePane(
                                        0,
                                        FILA_ENCABEZADO + 1);

                        // ============================================================
                        // LOGO
                        // ============================================================

                        byte[] logo = UtilExcel.decodificarImagenBase64(
                                        request.getLogoBase64());

                        if (logo != null &&
                                        logo.length > 0) {
                                UtilExcel.insertarLogoEstandar(
                                                libro,
                                                hoja,
                                                logo);
                        }

                        // ============================================================
                        // CABECERA
                        // ============================================================

                        final int MERGE_FIL_INI = 0;
                        final int MERGE_FIL_FIN = 4;
                        final int MERGE_COL_INI = 1;
                        final int MERGE_COL_FIN = 20;

                        for (int fila = MERGE_FIL_INI; fila <= MERGE_FIL_FIN; fila++) {

                                UtilExcel.combinarCeldas(
                                                hoja,
                                                fila,
                                                fila,
                                                MERGE_COL_INI,
                                                MERGE_COL_FIN);
                        }

                        CellStyle estiloTitulo = ConfiguracionExcel
                                        .crearEstiloTitulo(
                                                        libro);

                        UtilExcel.establecerTexto(
                                        hoja,
                                        0,
                                        1,
                                        UtilExcel.aMayusculasSeguras(
                                                        request.getEmpresa()),
                                        estiloTitulo);

                        String titulo = request.getTitulo() == null ||
                                        request.getTitulo().isEmpty()
                                                        ? "NOVEDADES DE TIMBRES"
                                                        : request.getTitulo();

                        UtilExcel.establecerTexto(
                                        hoja,
                                        1,
                                        1,
                                        UtilExcel.aMayusculasSeguras(
                                                        titulo),
                                        estiloTitulo);

                        if (request.getPeriodo() != null) {

                                String periodo = "PERIODO DEL REPORTE: " +
                                                safe(
                                                                request
                                                                                .getPeriodo()
                                                                                .getInicio())
                                                +
                                                " AL " +
                                                safe(
                                                                request
                                                                                .getPeriodo()
                                                                                .getFin());

                                UtilExcel.establecerTexto(
                                                hoja,
                                                2,
                                                1,
                                                periodo,
                                                estiloTitulo);
                        }

                        // ============================================================
                        // COLUMNAS
                        // ============================================================

                        final String[] HEADERS = {
                                        "ITEM",
                                        "IDENTIFICACIÓN",
                                        "CÓDIGO",
                                        "APELLIDO NOMBRE",
                                        "CIUDAD",
                                        "SUCURSAL",
                                        "RÉGIMEN",
                                        "DEPARTAMENTO",
                                        "CARGO",
                                        "FECHA TIMBRE",
                                        "HORA TIMBRE",
                                        "RELOJ",
                                        "ORIGEN",
                                        "AUTENTICACIÓN",
                                        "ACCIÓN",
                                        "NOVEDAD",
                                        "DETALLE CONEXIÓN",
                                        "OBSERVACIÓN",
                                        "DETALLE DE CAMBIOS",
                                        "UBICACIÓN",
                                        "IMAGEN"
                        };

                        final int[] ANCHOS = {
                                        10, // ITEM
                                        20, // IDENTIFICACIÓN
                                        16, // CÓDIGO
                                        30, // APELLIDO NOMBRE
                                        18, // CIUDAD
                                        18, // SUCURSAL
                                        20, // RÉGIMEN
                                        22, // DEPARTAMENTO
                                        20, // CARGO
                                        20, // FECHA TIMBRE
                                        16, // HORA TIMBRE
                                        18, // RELOJ
                                        18, // ORIGEN
                                        24, // AUTENTICACIÓN
                                        22, // ACCIÓN
                                        35, // NOVEDAD
                                        35, // DETALLE CONEXIÓN
                                        35, // OBSERVACIÓN
                                        45, // NOVEDADES GENERALES
                                        18, // UBICACIÓN
                                        18 // IMAGEN
                        };

                        final boolean[] FILTROS = {
                                        false, // ITEM
                                        true, // IDENTIFICACIÓN
                                        true, // CÓDIGO
                                        true, // APELLIDO NOMBRE
                                        true, // CIUDAD
                                        true, // SUCURSAL
                                        true, // RÉGIMEN
                                        true, // DEPARTAMENTO
                                        true, // CARGO
                                        true, // FECHA TIMBRE
                                        true, // HORA TIMBRE
                                        true, // RELOJ
                                        true, // ORIGEN
                                        true, // AUTENTICACIÓN
                                        true, // ACCIÓN
                                        true, // NOVEDAD
                                        true, // DETALLE CONEXIÓN
                                        true, // OBSERVACIÓN
                                        true, // NOVEDADES GENERALES
                                        true, // UBICACIÓN
                                        true // IMAGEN
                        };

                        Row filaHeader = UtilExcel.asegurarFila(
                                        hoja,
                                        FILA_ENCABEZADO);

                        for (int c = 0; c < HEADERS.length; c++) {

                                UtilExcel.establecerTexto(
                                                filaHeader,
                                                c,
                                                HEADERS[c],
                                                null);
                        }

                        CellStyle estiloEncabezado = ConfiguracionExcel
                                        .crearEstiloEncabezadoTabla(
                                                        libro);

                        UtilExcel.aplicarEstiloAFila(
                                        filaHeader,
                                        HEADERS.length,
                                        estiloEncabezado);

                        UtilExcel.establecerAnchosColumnas(
                                        hoja,
                                        ANCHOS);

                        hoja
                                        .getRow(FILA_ENCABEZADO)
                                        .setHeightInPoints(
                                                        18f);

                        // ============================================================
                        // CUERPO
                        // ============================================================

                        int filaDatosIni = FILA_ENCABEZADO + 1;

                        int filaAct = filaDatosIni;

                        int item = 1;

                        if (request.getDatos() != null) {

                                for (DatoGrupoDTO grupo : request.getDatos()) {

                                        if (grupo == null ||
                                                        grupo.getEmpleados() == null) {
                                                continue;
                                        }

                                        for (EmpleadoDTO empleado : grupo.getEmpleados()) {

                                                if (empleado == null) {
                                                        continue;
                                                }

                                                String nombreCompleto = (safe(
                                                                empleado
                                                                                .getApellido())
                                                                +
                                                                " " +
                                                                safe(
                                                                                empleado
                                                                                                .getNombre()))
                                                                .trim();

                                                List<TimbreDTO> timbres = empleado.getTimbres();

                                                if (timbres == null ||
                                                                timbres.isEmpty()) {

                                                        Row fila = UtilExcel.asegurarFila(
                                                                        hoja,
                                                                        filaAct++);

                                                        int c = 0;

                                                        UtilExcel.establecerValor(
                                                                        fila,
                                                                        c++,
                                                                        item++,
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getIdentificacion()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getCodigo()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        nombreCompleto,
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getCiudad()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getSucursal()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getRegimen()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getDepartamento()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getCargo()),
                                                                        null);

                                                        while (c < HEADERS.length) {

                                                                UtilExcel.establecerTexto(
                                                                                fila,
                                                                                c++,
                                                                                "",
                                                                                null);
                                                        }

                                                        continue;
                                                }

                                                for (TimbreDTO timbre : timbres) {

                                                        if (timbre == null) {
                                                                continue;
                                                        }

                                                        Row fila = UtilExcel.asegurarFila(
                                                                        hoja,
                                                                        filaAct++);

                                                        int c = 0;

                                                        UtilExcel.establecerValor(
                                                                        fila,
                                                                        c++,
                                                                        item++,
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getIdentificacion()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getCodigo()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        nombreCompleto,
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getCiudad()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getSucursal()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getRegimen()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getDepartamento()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        empleado
                                                                                                        .getCargo()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        fechaCortaExcel(
                                                                                        timbre
                                                                                                        .getFechaServidor()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        timbre
                                                                                                        .getHoraServidor()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        timbre
                                                                                                        .getId_reloj()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        timbre
                                                                                                        .getOrigen()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        formatearAutenticacion(
                                                                                        timbre
                                                                                                        .getTipoAutenticacion()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        mapAccion(
                                                                                        safe(
                                                                                                        timbre
                                                                                                                        .getAccion())),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        timbre
                                                                                                        .getNovedad()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(
                                                                                        timbre
                                                                                                        .getDetalleConexion()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(timbre.getObservacion()),
                                                                        null);

                                                        UtilExcel.establecerTexto(
                                                                        fila,
                                                                        c++,
                                                                        safe(timbre.getNovedadesGenerales()),
                                                                        null);

                                                        establecerUbicacionExcel(
                                                                        libro,
                                                                        fila,
                                                                        c++,
                                                                        timbre.getLatitud(), timbre.getLongitud());

                                                        establecerImagenExcel(
                                                                        libro,
                                                                        fila,
                                                                        c++,
                                                                        timbre
                                                                                        .getImagenUrl());
                                                }
                                        }
                                }
                        }

                        int ultimaFila = filaAct == filaDatosIni
                                        ? FILA_ENCABEZADO
                                        : filaAct - 1;

                        // ============================================================
                        // ESTILOS
                        // ============================================================

                        CellStyle estiloCentroBorde = ConfiguracionExcel
                                        .crearEstiloCentroConBorde(
                                                        libro);

                        CellStyle estiloIzqBorde = ConfiguracionExcel
                                        .crearEstiloIzquierdaConBorde(
                                                        libro);

                        UtilExcel.aplicarEstiloARegion(
                                        hoja,
                                        FILA_ENCABEZADO,
                                        FILA_ENCABEZADO,
                                        0,
                                        HEADERS.length - 1,
                                        estiloCentroBorde,
                                        true);

                        if (ultimaFila >= filaDatosIni) {

                                UtilExcel.aplicarEstiloARegion(
                                                hoja,
                                                filaDatosIni,
                                                ultimaFila,
                                                0,
                                                0,
                                                estiloCentroBorde,
                                                true);

                                UtilExcel.aplicarEstiloARegion(
                                                hoja,
                                                filaDatosIni,
                                                ultimaFila,
                                                1,
                                                HEADERS.length - 1,
                                                estiloIzqBorde,
                                                true);
                        }

                        // ============================================================
                        // LINKS
                        // ============================================================

                        CellStyle estiloLink = libro.createCellStyle();

                        estiloLink.cloneStyleFrom(
                                        estiloIzqBorde);

                        org.apache.poi.ss.usermodel.Font fuenteLink = libro.createFont();

                        fuenteLink.setColor(
                                        IndexedColors.BLUE
                                                        .getIndex());

                        fuenteLink.setUnderline(
                                        org.apache.poi.ss.usermodel.Font.U_SINGLE);

                        estiloLink.setFont(
                                        fuenteLink);

                        final int COLUMNA_UBICACION = 19;
                        final int COLUMNA_IMAGEN = 20;

                        for (int f = filaDatosIni; f <= ultimaFila; f++) {

                                Row fila = hoja.getRow(f);

                                if (fila == null) {
                                        continue;
                                }

                                org.apache.poi.ss.usermodel.Cell celdaUbicacion = fila.getCell(
                                                COLUMNA_UBICACION);

                                if (celdaUbicacion != null &&
                                                celdaUbicacion
                                                                .getHyperlink() != null) {

                                        celdaUbicacion.setCellStyle(
                                                        estiloLink);
                                }

                                org.apache.poi.ss.usermodel.Cell celdaImagen = fila.getCell(
                                                COLUMNA_IMAGEN);

                                if (celdaImagen != null &&
                                                celdaImagen
                                                                .getHyperlink() != null) {

                                        celdaImagen.setCellStyle(
                                                        estiloLink);
                                }
                        }

                        // ============================================================
                        // TABLA
                        // ============================================================

                        if (ultimaFila >= filaDatosIni) {

                                UtilExcel.crearTablaEstilizada(
                                                hoja,
                                                "NovedadesTimbresTabla",
                                                FILA_ENCABEZADO,
                                                0,
                                                ultimaFila,
                                                HEADERS.length - 1,
                                                true,
                                                FILTROS);
                        }

                        libro.write(
                                        baos);

                        return baos.toByteArray();

                } catch (IllegalArgumentException e) {

                        throw e;

                } catch (Exception e) {

                        throw new ReportBuildException(
                                        "No se pudo generar NovedadesTimbres.xlsx",
                                        e);
                }
        }

        // ============================================================
        // UBICACIÓN
        // ============================================================

        private String construirUrlMaps(
                        String latitud,
                        String longitud) {

                String lat = safe(latitud).trim();

                String lon = safe(longitud).trim();

                if (lat.isBlank() ||
                                lon.isBlank() ||
                                "0".equals(lat) ||
                                "0".equals(lon)) {
                        return "";
                }

                return "https://www.google.com/maps/search/?api=1&query="
                                + lat +
                                "," +
                                lon;
        }

        private PdfPCell crearCeldaUbicacionPDF(
                        String latitud,
                        String longitud,
                        Color fondo) {

                String url = construirUrlMaps(
                                latitud,
                                longitud);

                PdfPCell celda = ReporteUtil.crearCelda(
                                "",
                                ReporteUtil
                                                .fuenteTablaData(),
                                fondo);

                celda.setHorizontalAlignment(
                                Element.ALIGN_CENTER);

                celda.setVerticalAlignment(
                                Element.ALIGN_MIDDLE);

                if (url.isBlank()) {
                        return celda;
                }

                Font fuenteBase = ReporteUtil
                                .fuenteTablaData();

                Font fuenteLink = new Font(
                                fuenteBase.getFamily(),
                                fuenteBase.getSize(),
                                Font.UNDERLINE,
                                Color.BLUE);

                Chunk enlace = new Chunk(
                                "Ubicación",
                                fuenteLink);

                enlace.setAnchor(
                                url);

                celda.setPhrase(
                                new Phrase(
                                                enlace));

                return celda;
        }

        private void establecerUbicacionExcel(
                        XSSFWorkbook libro,
                        Row fila,
                        int columna,
                        String latitud,
                        String longitud) {

                String url = construirUrlMaps(
                                latitud,
                                longitud);

                if (url.isBlank()) {

                        UtilExcel.establecerTexto(
                                        fila,
                                        columna,
                                        "",
                                        null);

                        return;
                }

                UtilExcel.establecerTexto(
                                fila,
                                columna,
                                "Ubicación",
                                null);

                org.apache.poi.ss.usermodel.Cell celda = fila.getCell(columna);

                CreationHelper helper = libro.getCreationHelper();

                Hyperlink hyperlink = helper.createHyperlink(
                                HyperlinkType.URL);

                hyperlink.setAddress(url);

                celda.setHyperlink(
                                hyperlink);
        }

        // ============================================================
        // IMAGEN
        // ============================================================

        private PdfPCell crearCeldaImagenPDF(
                        String imagenUrl,
                        Color fondo) {

                PdfPCell celda = ReporteUtil.crearCelda(
                                "",
                                ReporteUtil
                                                .fuenteTablaData(),
                                fondo);

                celda.setHorizontalAlignment(
                                Element.ALIGN_CENTER);

                celda.setVerticalAlignment(
                                Element.ALIGN_MIDDLE);

                String url = safe(
                                imagenUrl).trim();

                if (url.isBlank()) {
                        return celda;
                }

                Font fuenteBase = ReporteUtil
                                .fuenteTablaData();

                Font fuenteLink = new Font(
                                fuenteBase.getFamily(),
                                fuenteBase.getSize(),
                                Font.UNDERLINE,
                                Color.BLUE);

                Chunk enlace = new Chunk(
                                "Imagen",
                                fuenteLink);

                enlace.setAnchor(
                                url);

                celda.setPhrase(
                                new Phrase(
                                                enlace));

                return celda;
        }

        private void establecerImagenExcel(
                        XSSFWorkbook libro,
                        Row fila,
                        int columna,
                        String imagenUrl) {

                String url = safe(
                                imagenUrl).trim();

                if (url.isBlank()) {

                        UtilExcel.establecerTexto(
                                        fila,
                                        columna,
                                        "",
                                        null);

                        return;
                }

                UtilExcel.establecerTexto(
                                fila,
                                columna,
                                "Imagen",
                                null);

                org.apache.poi.ss.usermodel.Cell celda = fila.getCell(columna);

                CreationHelper helper = libro.getCreationHelper();

                Hyperlink hyperlink = helper.createHyperlink(
                                HyperlinkType.URL);

                hyperlink.setAddress(url);

                celda.setHyperlink(
                                hyperlink);
        }

        // ============================================================
        // FORMATEOS
        // ============================================================

        private String formatearAutenticacion(
                        String valor) {

                String autenticacion = safe(valor)
                                .trim()
                                .toUpperCase();

                switch (autenticacion) {

                        case "BIOMETRICA":
                                return "Biométrica";

                        case "CREDENCIAL_DISPOSITIVO":
                                return "Credencial dispositivo";

                        case "NINGUNA":
                                return "Ninguna";

                        case "DESCONOCIDA":
                                return "Desconocida";

                        default:
                                return autenticacion.isBlank()
                                                ? "No registrado"
                                                : valor;
                }
        }

        private String mapAccion(
                        String cod) {

                if (cod == null) {
                        return "";
                }

                String k = cod.trim()
                                .toUpperCase();

                switch (k) {

                        case "EOS":
                                return "Entrada o salida";

                        case "AES":
                                return "Inicio o fin alimentación";

                        case "PES":
                                return "Inicio o fin permiso";

                        case "E":
                                return "Entrada";

                        case "S":
                                return "Salida";

                        case "I/A":
                                return "Inicio alimentación";

                        case "F/A":
                                return "Fin alimentación";

                        case "I/P":
                                return "Inicio permiso";

                        case "F/P":
                                return "Fin permiso";

                        case "HA":
                                return "Timbre libre";

                        case "D":
                                return "Desconocido";

                        default:
                                return cod;
                }
        }

        private String safe(
                        String val) {

                return (val == null ||
                                val.equalsIgnoreCase(
                                                "null"))
                                                                ? ""
                                                                : val;
        }

        private String fechaCortaExcel(
                        String fecha) {

                String valor = safe(fecha);

                if (valor.isBlank()) {
                        return "";
                }

                try {

                        return valor.length() >= 10
                                        ? valor.substring(0, 10)
                                        : valor;

                } catch (Exception e) {

                        return valor;
                }
        }

        private String formatearFechaSegura(
                        String fecha) {

                String valor = safe(fecha);

                if (valor.isBlank()) {
                        return "";
                }

                try {

                        return ReporteUtil
                                        .formatearFechaConDia(
                                                        valor);

                } catch (Exception e) {

                        return valor;
                }
        }

        private int contarRegistrosTotales(
                        ReporteNovedadesTimbresRequest request) {

                int total = 0;

                if (request == null ||
                                request.getDatos() == null) {
                        return total;
                }

                for (DatoGrupoDTO grupo : request.getDatos()) {

                        if (grupo == null ||
                                        grupo.getEmpleados() == null) {
                                continue;
                        }

                        for (EmpleadoDTO empleado : grupo.getEmpleados()) {

                                if (empleado != null &&
                                                empleado.getTimbres() != null) {

                                        total += empleado
                                                        .getTimbres()
                                                        .size();
                                }
                        }
                }

                return total;
        }
}