package com.casapazmino.microservicio_reportes.service;

import com.casapazmino.microservicio_reportes.model.ReportePeriodosVacaciones.ReportePeriodosVacaciones.ReportePeriodosVacacionesRequest;
import com.casapazmino.microservicio_reportes.util.ConfiguracionExcel;
import com.casapazmino.microservicio_reportes.util.ConfiguracionPaginaPDF;
import com.casapazmino.microservicio_reportes.util.ReportBuildException;
import com.casapazmino.microservicio_reportes.util.ReporteUtil;
import com.casapazmino.microservicio_reportes.util.UtilExcel;

import org.openpdf.text.Document;
import org.openpdf.text.Element;
import org.openpdf.text.Image;
import org.openpdf.text.PageSize;
import org.openpdf.text.Paragraph;

import org.openpdf.text.pdf.PdfPTable;
import org.openpdf.text.pdf.PdfWriter;
import org.openpdf.text.pdf.PdfPCell;
import org.openpdf.text.Rectangle;
import org.openpdf.text.Phrase;

import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import org.springframework.stereotype.Service;

import java.awt.Color;
import java.io.ByteArrayOutputStream;
import java.util.Objects;

import com.casapazmino.microservicio_reportes.model.ReportePeriodosVacaciones.ReportePeriodosVacaciones.GrupoPeriodoDTO;
import com.casapazmino.microservicio_reportes.model.ReportePeriodosVacaciones.ReportePeriodosVacaciones.EmpleadoPeriodoDTO;

import com.casapazmino.microservicio_reportes.model.ReportePeriodosVacaciones.ReportePeriodosVacaciones.PeriodoVacacionDTO;

@Service
public class ReportePeriodosVacacionesService {

    // =====================================================================================
    // PDF
    // =====================================================================================
    public byte[] generarReportePeriodosVacacionesPDF(
            ReportePeriodosVacacionesRequest request) {

        if (request == null) {
            throw new IllegalArgumentException(
                    "La información del reporte de períodos de vacaciones es obligatoria.");
        }

        Document document = null;
        PdfWriter writer = null;
        ByteArrayOutputStream baos = null;

        try {

            baos = new ByteArrayOutputStream();

            // Reporte horizontal debido a la cantidad de columnas
            document = new Document(
                    PageSize.A4.rotate(),
                    30,
                    30,
                    30,
                    50);

            writer = PdfWriter.getInstance(
                    document,
                    baos);

            // Configuración general:
            // usuario, marca de agua, pie de página y paginación
            writer.setPageEvent(
                    new ConfiguracionPaginaPDF(
                            Objects.toString(
                                    request.getUsuario(),
                                    ""),
                            Objects.toString(
                                    request.getFraseMarcaAgua(),
                                    ""),
                            Objects.toString(
                                    request.getColorPrincipal(),
                                    "")));

            document.open();

            // =====================================================
            // LOGO
            // =====================================================
            Image logo = ReporteUtil.obtenerLogo(
                    request.getLogoBase64());

            if (logo != null) {
                document.add(logo);
            }

            // =====================================================
            // EMPRESA
            // =====================================================
            document.add(
                    ReporteUtil.crearTituloEmpresa(
                            Objects.toString(
                                    request.getEmpresa(),
                                    "").toUpperCase()));

            // =====================================================
            // TÍTULO DEL REPORTE
            // =====================================================
            String tipoUsuarios = Integer.valueOf(1).equals(
                    request.getOpcionBusqueda())
                            ? "ACTIVOS"
                            : "INACTIVOS";

            document.add(
                    ReporteUtil.crearTituloReporte(
                            "PERIODOS DE VACACIONES USUARIOS - "
                                    + tipoUsuarios));

            // =====================================================
            // SIN INFORMACIÓN
            // =====================================================
            if (request.getGrupos() == null ||
                    request.getGrupos().isEmpty()) {

                Paragraph sinDatos = new Paragraph(
                        "Sin datos para mostrar",
                        ReporteUtil.fuenteTexto());

                sinDatos.setAlignment(Element.ALIGN_CENTER);
                sinDatos.setSpacingBefore(20f);

                document.add(sinDatos);

            } else {

                Color colorSecundario = ReporteUtil.convertirHexAColor(
                        request.getColorSecundario());

                Color colorPrincipal = ReporteUtil.convertirHexAColor(
                        request.getColorPrincipal());

                Color zebra = ReporteUtil.colorZebraClaro();

                String criterio = Objects.toString(
                        request.getCriterio(),
                        "").toLowerCase();

                for (GrupoPeriodoDTO grupo : request.getGrupos()) {

                    if (grupo == null) {
                        continue;
                    }

                    // =====================================================
                    // CABECERA DEL GRUPO
                    // =====================================================
                    String descripcion = "";

                    switch (criterio) {

                        case "r":
                            descripcion = "RÉGIMEN: "
                                    + Objects.toString(grupo.getNombre(), "");
                            break;

                        case "d":
                            descripcion = "DEPARTAMENTO: "
                                    + Objects.toString(grupo.getDepartamento(), "");
                            break;

                        case "c":
                            descripcion = "CARGO: "
                                    + Objects.toString(grupo.getNombre(), "");
                            break;

                        case "s":
                            descripcion = "CIUDAD: "
                                    + Objects.toString(grupo.getCiudad(), "")
                                    + "    SUCURSAL: "
                                    + Objects.toString(grupo.getSucursal(), "");
                            break;

                        case "e":
                            descripcion = "LISTA EMPLEADOS";
                            break;

                        default:
                            descripcion = "";
                            break;
                    }

                    int numeroRegistros = grupo.getEmpleados() == null
                            ? 0
                            : grupo.getEmpleados()
                                    .stream()
                                    .filter(Objects::nonNull)
                                    .mapToInt(emp -> emp.getPeriodos() == null
                                            ? 0
                                            : emp.getPeriodos().size())
                                    .sum();

                    PdfPTable tablaGrupo = new PdfPTable(2);

                    tablaGrupo.setWidthPercentage(100);
                    tablaGrupo.setWidths(new float[] { 8f, 2f });
                    tablaGrupo.setSpacingBefore(10f);
                    tablaGrupo.setSpacingAfter(10f);

                    PdfPCell celdaTitulo = new PdfPCell(
                            new Phrase(
                                    descripcion,
                                    ReporteUtil.fuenteEncabezadoTablaData()));

                    celdaTitulo.setBackgroundColor(colorSecundario);
                    celdaTitulo.setPadding(5f);
                    celdaTitulo.setBorder(
                            Rectangle.TOP
                                    | Rectangle.BOTTOM
                                    | Rectangle.LEFT);

                    tablaGrupo.addCell(celdaTitulo);

                    PdfPCell celdaContador = new PdfPCell(
                            new Phrase(
                                    "N° Registros: " + numeroRegistros,
                                    ReporteUtil.fuenteEncabezadoTablaData()));

                    celdaContador.setBackgroundColor(colorSecundario);
                    celdaContador.setHorizontalAlignment(
                            Element.ALIGN_RIGHT);
                    celdaContador.setVerticalAlignment(
                            Element.ALIGN_MIDDLE);
                    celdaContador.setPadding(5f);
                    celdaContador.setBorder(
                            Rectangle.TOP
                                    | Rectangle.BOTTOM
                                    | Rectangle.RIGHT);

                    tablaGrupo.addCell(celdaContador);

                    document.add(tablaGrupo);

                    // =====================================================
                    // EMPLEADOS DEL GRUPO
                    // =====================================================
                    if (grupo.getEmpleados() == null) {
                        continue;
                    }

                    for (EmpleadoPeriodoDTO empleado : grupo.getEmpleados()) {

                        if (empleado == null) {
                            continue;
                        }

                        // =====================================================
                        // INFORMACIÓN DEL EMPLEADO
                        // =====================================================

                        String nombreCompleto = (Objects.toString(
                                empleado.getApellido(),
                                "")
                                + " "
                                + Objects.toString(
                                        empleado.getNombre(),
                                        ""))
                                .trim();

                        PdfPTable infoEmpleado = new PdfPTable(3);

                        infoEmpleado.setWidthPercentage(100);
                        infoEmpleado.setWidths(
                                new float[] { 4f, 4f, 4f });

                        // FILA 1
                        infoEmpleado.addCell(
                                ReporteUtil.celdaInfoMixta(
                                        "C.C.:",
                                        Objects.toString(
                                                empleado.getIdentificacion(),
                                                ""),
                                        zebra));

                        infoEmpleado.addCell(
                                ReporteUtil.celdaInfoMixta(
                                        "EMPLEADO:",
                                        nombreCompleto,
                                        zebra));

                        infoEmpleado.addCell(
                                ReporteUtil.celdaInfoMixta(
                                        "COD:",
                                        Objects.toString(
                                                empleado.getCodigo(),
                                                ""),
                                        zebra));

                        // FILA 2
                        infoEmpleado.addCell(
                                ReporteUtil.celdaInfoMixta(
                                        "CIUDAD:",
                                        Objects.toString(
                                                empleado.getCiudad(),
                                                ""),
                                        zebra));

                        infoEmpleado.addCell(
                                ReporteUtil.celdaInfoMixta(
                                        "RÉGIMEN LABORAL:",
                                        Objects.toString(
                                                empleado.getRegimen(),
                                                ""),
                                        zebra));

                        infoEmpleado.addCell(
                                ReporteUtil.celdaInfoMixta(
                                        "DEPARTAMENTO:",
                                        Objects.toString(
                                                empleado.getDepartamento(),
                                                ""),
                                        zebra));

                        // FILA 3
                        PdfPCell cargo = ReporteUtil.celdaInfoMixta(
                                "CARGO:",
                                Objects.toString(
                                        empleado.getCargo(),
                                        ""),
                                zebra);

                        cargo.setColspan(2);

                        infoEmpleado.addCell(cargo);

                        infoEmpleado.addCell(
                                ReporteUtil.celdaInfoMixta(
                                        "ROL:",
                                        Objects.toString(
                                                empleado.getRol(),
                                                ""),
                                        zebra));

                        // CONTENEDOR EXTERNO
                        PdfPTable contenedoraEmpleado = new PdfPTable(1);

                        contenedoraEmpleado.setWidthPercentage(100);
                        contenedoraEmpleado.setSpacingAfter(7f);

                        PdfPCell contenedorEmpleado = new PdfPCell(infoEmpleado);

                        contenedorEmpleado.setPadding(0f);
                        contenedorEmpleado.setBorder(
                                Rectangle.BOX);

                        contenedoraEmpleado.addCell(
                                contenedorEmpleado);

                        document.add(
                                contenedoraEmpleado);

                        // =====================================================
                        // PERIODOS DEL EMPLEADO
                        // =====================================================
                        if (empleado.getPeriodos() == null ||
                                empleado.getPeriodos().isEmpty()) {
                            continue;
                        }

                        PdfPTable tablaPeriodos = new PdfPTable(15);

                        tablaPeriodos.setWidthPercentage(100);

                        tablaPeriodos.setWidths(
                                new float[] {
                                        0.7f, // N°
                                        3.4f, // Descripción
                                        1.5f, // Inicio período
                                        1.5f, // Fin período
                                        1.6f, // Fecha carga inicial
                                        1.8f, // Días iniciales / transferidos
                                        1.6f, // Fecha carga vacaciones
                                        1.5f, // Días cargados
                                        1.6f, // Años transcurridos
                                        1.6f, // Días adicionales
                                        1.4f, // Días perdidos
                                        1.4f, // Días usados
                                        1.4f, // Total
                                        2.2f, // Total D/H/M
                                        1.3f // Estado
                                });

                        tablaPeriodos.setHeaderRows(2);
                        tablaPeriodos.setSpacingAfter(10f);

                        // =====================================================
                        // ENCABEZADO NIVEL 1
                        // =====================================================

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "N°",
                                        colorPrincipal,
                                        2,
                                        1));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "DESCRIPCIÓN",
                                        colorPrincipal,
                                        2,
                                        1));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "PERIODO",
                                        colorPrincipal,
                                        1,
                                        2));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "CARGA INICIAL",
                                        colorPrincipal,
                                        1,
                                        2));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "CARGA VACACIONES",
                                        colorPrincipal,
                                        1,
                                        2));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "ANTIGÜEDAD",
                                        colorPrincipal,
                                        1,
                                        2));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "VACACIONES TOTALES",
                                        colorPrincipal,
                                        1,
                                        4));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "ESTADO",
                                        colorPrincipal,
                                        2,
                                        1));

                        // =====================================================
                        // ENCABEZADO NIVEL 2
                        // =====================================================

                        // PERIODO
                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "INICIO",
                                        colorPrincipal));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "FIN",
                                        colorPrincipal));

                        // CARGA INICIAL
                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "FECHA",
                                        colorPrincipal));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "DÍAS INICIALES / TRANSFERIDOS",
                                        colorPrincipal));

                        // CARGA VACACIONES
                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "FECHA",
                                        colorPrincipal));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "DÍAS CARGADOS",
                                        colorPrincipal));

                        // ANTIGÜEDAD
                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "AÑOS TRANSCURRIDOS",
                                        colorPrincipal));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "DÍAS ADICIONALES",
                                        colorPrincipal));

                        // VACACIONES TOTALES
                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "DÍAS PERDIDOS",
                                        colorPrincipal));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "DÍAS USADOS",
                                        colorPrincipal));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "TOTAL",
                                        colorPrincipal));

                        tablaPeriodos.addCell(
                                ReporteUtil.celdaEncabezadoTabla(
                                        "TOTAL (D/H/M)",
                                        colorPrincipal));

                        // =====================================================
                        // FILAS DE PERIODOS
                        // =====================================================

                        int numeroPeriodo = 1;

                        for (PeriodoVacacionDTO periodo : empleado.getPeriodos()) {

                            if (periodo == null) {
                                continue;
                            }

                            Color fondo = numeroPeriodo % 2 == 0
                                    ? zebra
                                    : Color.WHITE;

                            // FECHAS
                            String fechaInicio = ReporteUtil.formatearFechaReporte(
                                    periodo.getFecha_inicio(),
                                    request.getFormatoFecha());

                            String fechaFinal = ReporteUtil.formatearFechaReporte(
                                    periodo.getFecha_final(),
                                    request.getFormatoFecha());

                            String fechaCargaInicial = ReporteUtil.formatearFechaReporte(
                                    periodo.getFecha_desde(),
                                    request.getFormatoFecha());

                            String fechaCargaVacaciones = ReporteUtil.formatearFechaReporte(
                                    periodo.getFecha_acreditar_vacaciones(),
                                    request.getFormatoFecha());

                            // DÍAS INICIALES / TRANSFERIDOS
                            double diasIniciales = periodo.getDias_iniciales() == null
                                    ? 0
                                    : periodo.getDias_iniciales();

                            double saldoTransferido = periodo.getSaldo_transferido() == null
                                    ? 0
                                    : periodo.getSaldo_transferido();

                            double valorInicial = diasIniciales != 0
                                    ? diasIniciales
                                    : saldoTransferido;

                            // DÍAS USADOS:
                            // vacaciones utilizadas + antigüedad utilizada
                            double usadosVacaciones = periodo.getUsados_dias_vacacion() == null
                                    ? 0
                                    : periodo.getUsados_dias_vacacion();

                            double usadosAntiguedad = periodo.getUsados_antiguedad() == null
                                    ? 0
                                    : periodo.getUsados_antiguedad();

                            double diasUsados = usadosVacaciones + usadosAntiguedad;

                            // TOTAL DÍAS/HORAS/MINUTOS
                            String totalDhm = ReporteUtil.convertirDiasAHorasMinutos(
                                    periodo.getDias_vacacion(),
                                    empleado.getHora_trabaja(),
                                    empleado.getHora_estandar());

                            // ESTADO
                            String estado = Boolean.TRUE.equals(periodo.getEstado())
                                    ? "ACTIVO"
                                    : "INACTIVO";

                            // =====================================================
                            // AGREGAR CELDAS
                            // =====================================================

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            String.valueOf(numeroPeriodo),
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataIzquierda(
                                            Objects.toString(
                                                    periodo.getObservacion(),
                                                    ""),
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            fechaInicio,
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            fechaFinal,
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            fechaCargaInicial,
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            formatearDecimal(valorInicial),
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            fechaCargaVacaciones,
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            formatearDecimal(
                                                    periodo.getDias_cargados()),
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            Objects.toString(
                                                    periodo.getAnios_antiguedad(),
                                                    ""),
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            formatearDecimal(
                                                    periodo.getDias_antiguedad()),
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            formatearDecimal(
                                                    periodo.getDias_perdidos()),
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            formatearDecimal(diasUsados),
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            formatearDecimal(
                                                    periodo.getDias_vacacion()),
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            totalDhm,
                                            fondo));

                            tablaPeriodos.addCell(
                                    ReporteUtil.celdaDataCentro(
                                            estado,
                                            fondo));

                            numeroPeriodo++;
                        }

                        document.add(tablaPeriodos);
                    }
                }
            }

            document.close();

            return baos.toByteArray();

        } catch (IllegalArgumentException e) {

            throw e;

        } catch (Exception e) {

            throw new ReportBuildException(
                    "No se pudo generar PeriodosVacaciones.pdf",
                    e);

        } finally {

            if (document != null &&
                    document.isOpen()) {
                try {
                    document.close();
                } catch (Exception ignored) {
                }
            }

            if (writer != null) {
                try {
                    writer.close();
                } catch (Exception ignored) {
                }
            }

            if (baos != null) {
                try {
                    baos.close();
                } catch (Exception ignored) {
                }
            }
        }
    }

    // =====================================================================================
    // EXCEL
    // =====================================================================================
    public byte[] generarReportePeriodosVacacionesExcel(
            ReportePeriodosVacacionesRequest request) {

        if (request == null) {
            throw new IllegalArgumentException(
                    "La información del reporte de períodos de vacaciones es obligatoria.");
        }

        try (
                XSSFWorkbook libro = new XSSFWorkbook();
                ByteArrayOutputStream baos = new ByteArrayOutputStream()) {

            // =====================================================
            // HOJA
            // =====================================================
            XSSFSheet hoja = libro.createSheet(
                    "Periodos_Vacaciones");

            final int COLUMNA_INICIAL = 0;
            final int COLUMNA_FINAL = 14;

            // =====================================================
            // ESTILOS GENERALES
            // =====================================================
            CellStyle estiloTitulo = ConfiguracionExcel.crearEstiloTitulo(libro);

            CellStyle estiloEncabezado = ConfiguracionExcel.crearEstiloHeaderAzul(libro);

            CellStyle estiloSubEncabezado = ConfiguracionExcel.crearEstiloSubHeaderAzul(libro);

            CellStyle estiloCentro = ConfiguracionExcel.crearEstiloCentroConBorde(libro);

            CellStyle estiloDecimal = libro.createCellStyle();
            estiloDecimal.cloneStyleFrom(estiloCentro);
            estiloDecimal.setDataFormat(
                    libro.createDataFormat().getFormat("0.00"));

            CellStyle estiloIzquierda = ConfiguracionExcel.crearEstiloIzquierdaConBorde(libro);

            CellStyle estiloFranja = ConfiguracionExcel.crearEstiloFranjaVerde(libro);

            CellStyle estiloCabeceraEmpleado = ConfiguracionExcel.crearEstiloCabeceraGris(libro);

            // =====================================================
            // ANCHOS DE COLUMNAS
            // =====================================================
            UtilExcel.establecerAnchosColumnas(
                    hoja,
                    new int[] {
                            6, // N°
                            30, // Descripción
                            14, // Inicio
                            14, // Fin
                            14, // Fecha carga inicial
                            18, // Días iniciales / transferidos
                            14, // Fecha carga vacaciones
                            14, // Días cargados
                            15, // Años transcurridos
                            15, // Días adicionales
                            14, // Días perdidos
                            14, // Días usados
                            14, // Total
                            22, // Total D/H/M
                            14 // Estado
                    });

            // =====================================================
            // LOGO
            // =====================================================
            byte[] logo = UtilExcel.decodificarImagenBase64(
                    request.getLogoBase64());

            if (logo != null && logo.length > 0) {
                UtilExcel.insertarLogoEstandar(
                        libro,
                        hoja,
                        logo);
            }

            int fila = 0;

            // =====================================================
            // EMPRESA
            // =====================================================
            UtilExcel.combinarCeldas(
                    hoja,
                    fila,
                    fila,
                    COLUMNA_INICIAL,
                    COLUMNA_FINAL);

            UtilExcel.aplicarEstiloARegion(
                    hoja,
                    fila,
                    fila,
                    COLUMNA_INICIAL,
                    COLUMNA_FINAL,
                    estiloTitulo,
                    true);

            UtilExcel.establecerTexto(
                    hoja,
                    fila++,
                    COLUMNA_INICIAL,
                    UtilExcel.aMayusculasSeguras(
                            Objects.toString(
                                    request.getEmpresa(),
                                    "")),
                    estiloTitulo);

            // =====================================================
            // TÍTULO
            // =====================================================
            String tipoUsuarios = Integer.valueOf(1).equals(
                    request.getOpcionBusqueda())
                            ? "ACTIVOS"
                            : "INACTIVOS";

            UtilExcel.combinarCeldas(
                    hoja,
                    fila,
                    fila,
                    COLUMNA_INICIAL,
                    COLUMNA_FINAL);

            UtilExcel.aplicarEstiloARegion(
                    hoja,
                    fila,
                    fila,
                    COLUMNA_INICIAL,
                    COLUMNA_FINAL,
                    estiloTitulo,
                    true);

            UtilExcel.establecerTexto(
                    hoja,
                    fila++,
                    COLUMNA_INICIAL,
                    "PERIODOS DE VACACIONES USUARIOS - "
                            + tipoUsuarios,
                    estiloTitulo);

            // Espacio antes de los datos
            fila += 4;

            // =====================================================
            // DATOS
            // =====================================================
            if (request.getGrupos() == null ||
                    request.getGrupos().isEmpty()) {

                UtilExcel.combinarCeldas(
                        hoja,
                        fila,
                        fila,
                        COLUMNA_INICIAL,
                        COLUMNA_FINAL);

                UtilExcel.aplicarEstiloARegion(
                        hoja,
                        fila,
                        fila,
                        COLUMNA_INICIAL,
                        COLUMNA_FINAL,
                        estiloCentro,
                        true);

                UtilExcel.establecerTexto(
                        hoja,
                        fila,
                        COLUMNA_INICIAL,
                        "Sin datos para mostrar",
                        estiloCentro);

            } else {

                String criterio = Objects.toString(
                        request.getCriterio(),
                        "").toLowerCase();

                for (GrupoPeriodoDTO grupo : request.getGrupos()) {

                    if (grupo == null) {
                        continue;
                    }

                    // =================================================
                    // CABECERA DEL GRUPO
                    // =================================================
                    String descripcion = "";
                    String establecimiento = "";

                    switch (criterio) {

                        case "r":
                            descripcion = "RÉGIMEN: "
                                    + Objects.toString(
                                            grupo.getNombre(),
                                            "");
                            break;

                        case "d":
                            descripcion = "DEPARTAMENTO: "
                                    + Objects.toString(
                                            grupo.getDepartamento(),
                                            "");
                            break;

                        case "c":
                            descripcion = "CARGO: "
                                    + Objects.toString(
                                            grupo.getNombre(),
                                            "");
                            break;

                        case "s":
                            descripcion = "CIUDAD: "
                                    + Objects.toString(
                                            grupo.getCiudad(),
                                            "");

                            establecimiento = "SUCURSAL: "
                                    + Objects.toString(
                                            grupo.getSucursal(),
                                            "");
                            break;

                        case "e":
                            descripcion = "LISTA EMPLEADOS";
                            break;

                        default:
                            descripcion = "";
                            break;
                    }

                    int numeroRegistros = grupo.getEmpleados() == null
                            ? 0
                            : grupo.getEmpleados()
                                    .stream()
                                    .filter(Objects::nonNull)
                                    .mapToInt(emp -> emp.getPeriodos() == null
                                            ? 0
                                            : emp.getPeriodos().size())
                                    .sum();

                    // DESCRIPCIÓN
                    UtilExcel.combinarCeldas(
                            hoja,
                            fila,
                            fila,
                            0,
                            5);

                    UtilExcel.aplicarEstiloARegion(
                            hoja,
                            fila,
                            fila,
                            0,
                            5,
                            estiloFranja,
                            true);

                    UtilExcel.establecerTexto(
                            hoja,
                            fila,
                            0,
                            descripcion,
                            estiloFranja);

                    // ESTABLECIMIENTO
                    UtilExcel.combinarCeldas(
                            hoja,
                            fila,
                            fila,
                            6,
                            11);

                    UtilExcel.aplicarEstiloARegion(
                            hoja,
                            fila,
                            fila,
                            6,
                            11,
                            estiloFranja,
                            true);

                    UtilExcel.establecerTexto(
                            hoja,
                            fila,
                            6,
                            establecimiento,
                            estiloFranja);

                    // N° REGISTROS
                    UtilExcel.combinarCeldas(
                            hoja,
                            fila,
                            fila,
                            12,
                            14);

                    UtilExcel.aplicarEstiloARegion(
                            hoja,
                            fila,
                            fila,
                            12,
                            14,
                            estiloFranja,
                            true);

                    UtilExcel.establecerTexto(
                            hoja,
                            fila,
                            12,
                            "N° Registros: " + numeroRegistros,
                            estiloFranja);

                    fila++;

                    // =================================================
                    // EMPLEADOS
                    // =================================================
                    if (grupo.getEmpleados() == null) {
                        continue;
                    }

                    for (EmpleadoPeriodoDTO empleado : grupo.getEmpleados()) {

                        if (empleado == null) {
                            continue;
                        }

                        // ---------------------------------------------
                        // RÉGIMEN
                        // ---------------------------------------------
                        UtilExcel.combinarCeldas(
                                hoja,
                                fila,
                                fila,
                                0,
                                14);

                        UtilExcel.aplicarEstiloARegion(
                                hoja,
                                fila,
                                fila,
                                0,
                                14,
                                estiloCabeceraEmpleado,
                                true);

                        UtilExcel.establecerTexto(
                                hoja,
                                fila++,
                                0,
                                "RÉGIMEN: "
                                        + Objects.toString(
                                                empleado.getRegimen(),
                                                ""),
                                estiloCabeceraEmpleado);

                        // ---------------------------------------------
                        // DEPARTAMENTO / CARGO
                        // ---------------------------------------------
                        UtilExcel.combinarCeldas(
                                hoja,
                                fila,
                                fila,
                                0,
                                7);

                        UtilExcel.aplicarEstiloARegion(
                                hoja,
                                fila,
                                fila,
                                0,
                                7,
                                estiloCabeceraEmpleado,
                                true);

                        UtilExcel.establecerTexto(
                                hoja,
                                fila,
                                0,
                                "DEPARTAMENTO: "
                                        + Objects.toString(
                                                empleado.getDepartamento(),
                                                ""),
                                estiloCabeceraEmpleado);

                        UtilExcel.combinarCeldas(
                                hoja,
                                fila,
                                fila,
                                8,
                                14);

                        UtilExcel.aplicarEstiloARegion(
                                hoja,
                                fila,
                                fila,
                                8,
                                14,
                                estiloCabeceraEmpleado,
                                true);

                        UtilExcel.establecerTexto(
                                hoja,
                                fila++,
                                8,
                                "CARGO: "
                                        + Objects.toString(
                                                empleado.getCargo(),
                                                ""),
                                estiloCabeceraEmpleado);

                        // ---------------------------------------------
                        // EMPLEADO
                        // ---------------------------------------------
                        String nombreCompleto = (Objects.toString(
                                empleado.getApellido(),
                                "")
                                + " "
                                + Objects.toString(
                                        empleado.getNombre(),
                                        ""))
                                .trim();

                        UtilExcel.combinarCeldas(
                                hoja,
                                fila,
                                fila,
                                0,
                                14);

                        UtilExcel.aplicarEstiloARegion(
                                hoja,
                                fila,
                                fila,
                                0,
                                14,
                                estiloCabeceraEmpleado,
                                true);

                        UtilExcel.establecerTexto(
                                hoja,
                                fila++,
                                0,
                                "EMPLEADO: " + nombreCompleto,
                                estiloCabeceraEmpleado);

                        // ---------------------------------------------
                        // C.C. / CÓDIGO / ROL
                        // ---------------------------------------------

                        // C.C.
                        UtilExcel.combinarCeldas(
                                hoja,
                                fila,
                                fila,
                                0,
                                4);

                        UtilExcel.aplicarEstiloARegion(
                                hoja,
                                fila,
                                fila,
                                0,
                                4,
                                estiloCabeceraEmpleado,
                                true);

                        UtilExcel.establecerTexto(
                                hoja,
                                fila,
                                0,
                                "C.C.: "
                                        + Objects.toString(
                                                empleado.getIdentificacion(),
                                                ""),
                                estiloCabeceraEmpleado);

                        // CÓDIGO
                        UtilExcel.combinarCeldas(
                                hoja,
                                fila,
                                fila,
                                5,
                                9);

                        UtilExcel.aplicarEstiloARegion(
                                hoja,
                                fila,
                                fila,
                                5,
                                9,
                                estiloCabeceraEmpleado,
                                true);

                        UtilExcel.establecerTexto(
                                hoja,
                                fila,
                                5,
                                "COD: "
                                        + Objects.toString(
                                                empleado.getCodigo(),
                                                ""),
                                estiloCabeceraEmpleado);

                        // ROL
                        UtilExcel.combinarCeldas(
                                hoja,
                                fila,
                                fila,
                                10,
                                14);

                        UtilExcel.aplicarEstiloARegion(
                                hoja,
                                fila,
                                fila,
                                10,
                                14,
                                estiloCabeceraEmpleado,
                                true);

                        UtilExcel.establecerTexto(
                                hoja,
                                fila++,
                                10,
                                "ROL: "
                                        + Objects.toString(
                                                empleado.getRol(),
                                                ""),
                                estiloCabeceraEmpleado);

                        // =================================================
                        // PERIODOS DEL EMPLEADO
                        // =================================================
                        if (empleado.getPeriodos() != null &&
                                !empleado.getPeriodos().isEmpty()) {

                            // =============================================
                            // ENCABEZADO NIVEL 1
                            // =============================================
                            int filaCabecera1 = fila;
                            int filaCabecera2 = fila + 1;

                            // N°
                            UtilExcel.combinarCeldas(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera2,
                                    0,
                                    0);

                            UtilExcel.aplicarEstiloARegion(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera2,
                                    0,
                                    0,
                                    estiloEncabezado,
                                    true);

                            UtilExcel.establecerTexto(
                                    hoja,
                                    filaCabecera1,
                                    0,
                                    "N°",
                                    estiloEncabezado);

                            // DESCRIPCIÓN
                            UtilExcel.combinarCeldas(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera2,
                                    1,
                                    1);

                            UtilExcel.aplicarEstiloARegion(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera2,
                                    1,
                                    1,
                                    estiloEncabezado,
                                    true);

                            UtilExcel.establecerTexto(
                                    hoja,
                                    filaCabecera1,
                                    1,
                                    "DESCRIPCIÓN",
                                    estiloEncabezado);

                            // PERIODO
                            UtilExcel.combinarCeldas(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    2,
                                    3);

                            UtilExcel.aplicarEstiloARegion(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    2,
                                    3,
                                    estiloEncabezado,
                                    true);

                            UtilExcel.establecerTexto(
                                    hoja,
                                    filaCabecera1,
                                    2,
                                    "PERIODO",
                                    estiloEncabezado);

                            // CARGA INICIAL
                            UtilExcel.combinarCeldas(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    4,
                                    5);

                            UtilExcel.aplicarEstiloARegion(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    4,
                                    5,
                                    estiloEncabezado,
                                    true);

                            UtilExcel.establecerTexto(
                                    hoja,
                                    filaCabecera1,
                                    4,
                                    "CARGA INICIAL",
                                    estiloEncabezado);

                            // CARGA VACACIONES
                            UtilExcel.combinarCeldas(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    6,
                                    7);

                            UtilExcel.aplicarEstiloARegion(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    6,
                                    7,
                                    estiloEncabezado,
                                    true);

                            UtilExcel.establecerTexto(
                                    hoja,
                                    filaCabecera1,
                                    6,
                                    "CARGA VACACIONES",
                                    estiloEncabezado);

                            // ANTIGÜEDAD
                            UtilExcel.combinarCeldas(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    8,
                                    9);

                            UtilExcel.aplicarEstiloARegion(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    8,
                                    9,
                                    estiloEncabezado,
                                    true);

                            UtilExcel.establecerTexto(
                                    hoja,
                                    filaCabecera1,
                                    8,
                                    "ANTIGÜEDAD",
                                    estiloEncabezado);

                            // VACACIONES TOTALES
                            UtilExcel.combinarCeldas(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    10,
                                    13);

                            UtilExcel.aplicarEstiloARegion(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera1,
                                    10,
                                    13,
                                    estiloEncabezado,
                                    true);

                            UtilExcel.establecerTexto(
                                    hoja,
                                    filaCabecera1,
                                    10,
                                    "VACACIONES TOTALES",
                                    estiloEncabezado);

                            // ESTADO
                            UtilExcel.combinarCeldas(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera2,
                                    14,
                                    14);

                            UtilExcel.aplicarEstiloARegion(
                                    hoja,
                                    filaCabecera1,
                                    filaCabecera2,
                                    14,
                                    14,
                                    estiloEncabezado,
                                    true);

                            UtilExcel.establecerTexto(
                                    hoja,
                                    filaCabecera1,
                                    14,
                                    "ESTADO",
                                    estiloEncabezado);

                            // =============================================
                            // ENCABEZADO NIVEL 2
                            // =============================================
                            Row subEncabezado = UtilExcel.asegurarFila(
                                    hoja,
                                    filaCabecera2);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    2,
                                    "INICIO",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    3,
                                    "FIN",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    4,
                                    "FECHA",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    5,
                                    "DÍAS INICIALES / TRANSFERIDOS",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    6,
                                    "FECHA",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    7,
                                    "DÍAS CARGADOS",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    8,
                                    "AÑOS TRANSCURRIDOS",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    9,
                                    "DÍAS ADICIONALES",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    10,
                                    "DÍAS PERDIDOS",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    11,
                                    "DÍAS USADOS",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    12,
                                    "TOTAL",
                                    estiloSubEncabezado);

                            UtilExcel.establecerTexto(
                                    subEncabezado,
                                    13,
                                    "TOTAL (D/H/M)",
                                    estiloSubEncabezado);

                            fila += 2;

                            // =============================================
                            // DATOS DE LOS PERIODOS
                            // =============================================
                            int numeroPeriodo = 1;

                            for (PeriodoVacacionDTO periodo : empleado.getPeriodos()) {

                                if (periodo == null) {
                                    continue;
                                }

                                Row filaPeriodo = UtilExcel.asegurarFila(
                                        hoja,
                                        fila++);

                                // -----------------------------------------
                                // FECHAS
                                // -----------------------------------------
                                String fechaInicio = ReporteUtil.formatearFechaReporte(
                                        periodo.getFecha_inicio(),
                                        request.getFormatoFecha());

                                String fechaFinal = ReporteUtil.formatearFechaReporte(
                                        periodo.getFecha_final(),
                                        request.getFormatoFecha());

                                String fechaCargaInicial = ReporteUtil.formatearFechaReporte(
                                        periodo.getFecha_desde(),
                                        request.getFormatoFecha());

                                String fechaCargaVacaciones = ReporteUtil.formatearFechaReporte(
                                        periodo.getFecha_acreditar_vacaciones(),
                                        request.getFormatoFecha());

                                // -----------------------------------------
                                // DÍAS INICIALES / TRANSFERIDOS
                                // -----------------------------------------
                                double diasIniciales = periodo.getDias_iniciales() == null
                                        ? 0
                                        : periodo.getDias_iniciales();

                                double saldoTransferido = periodo.getSaldo_transferido() == null
                                        ? 0
                                        : periodo.getSaldo_transferido();

                                double valorInicial = diasIniciales != 0
                                        ? diasIniciales
                                        : saldoTransferido;

                                // -----------------------------------------
                                // DÍAS USADOS
                                // -----------------------------------------
                                double usadosVacaciones = periodo.getUsados_dias_vacacion() == null
                                        ? 0
                                        : periodo.getUsados_dias_vacacion();

                                double usadosAntiguedad = periodo.getUsados_antiguedad() == null
                                        ? 0
                                        : periodo.getUsados_antiguedad();

                                double diasUsados = usadosVacaciones
                                        + usadosAntiguedad;

                                // -----------------------------------------
                                // TOTAL DÍAS / HORAS / MINUTOS
                                // -----------------------------------------
                                String totalDhm = ReporteUtil.convertirDiasAHorasMinutos(
                                        periodo.getDias_vacacion(),
                                        empleado.getHora_trabaja(),
                                        empleado.getHora_estandar());

                                String estado = Boolean.TRUE.equals(
                                        periodo.getEstado())
                                                ? "ACTIVO"
                                                : "INACTIVO";

                                // N°
                                UtilExcel.establecerValor(
                                        filaPeriodo,
                                        0,
                                        numeroPeriodo,
                                        estiloCentro);

                                // DESCRIPCIÓN
                                UtilExcel.establecerTexto(
                                        filaPeriodo,
                                        1,
                                        Objects.toString(
                                                periodo.getObservacion(),
                                                ""),
                                        estiloIzquierda);

                                // PERIODO
                                UtilExcel.establecerTexto(
                                        filaPeriodo,
                                        2,
                                        fechaInicio,
                                        estiloCentro);

                                UtilExcel.establecerTexto(
                                        filaPeriodo,
                                        3,
                                        fechaFinal,
                                        estiloCentro);

                                // CARGA INICIAL
                                UtilExcel.establecerTexto(
                                        filaPeriodo,
                                        4,
                                        fechaCargaInicial,
                                        estiloCentro);

                                UtilExcel.establecerValor(
                                        filaPeriodo,
                                        5,
                                        valorInicial,
                                        estiloDecimal);

                                // CARGA VACACIONES
                                UtilExcel.establecerTexto(
                                        filaPeriodo,
                                        6,
                                        fechaCargaVacaciones,
                                        estiloCentro);

                                UtilExcel.establecerValor(
                                        filaPeriodo,
                                        7,
                                        periodo.getDias_cargados(),
                                        estiloDecimal);

                                // ANTIGÜEDAD
                                UtilExcel.establecerValor(
                                        filaPeriodo,
                                        8,
                                        periodo.getAnios_antiguedad(),
                                        estiloCentro);

                                UtilExcel.establecerValor(
                                        filaPeriodo,
                                        9,
                                        periodo.getDias_antiguedad(),
                                        estiloDecimal);

                                // VACACIONES TOTALES
                                UtilExcel.establecerValor(
                                        filaPeriodo,
                                        10,
                                        periodo.getDias_perdidos(),
                                        estiloDecimal);

                                UtilExcel.establecerValor(
                                        filaPeriodo,
                                        11,
                                        diasUsados,
                                        estiloDecimal);

                                UtilExcel.establecerValor(
                                        filaPeriodo,
                                        12,
                                        periodo.getDias_vacacion(),
                                        estiloDecimal);

                                UtilExcel.establecerTexto(
                                        filaPeriodo,
                                        13,
                                        totalDhm,
                                        estiloCentro);

                                // ESTADO
                                UtilExcel.establecerTexto(
                                        filaPeriodo,
                                        14,
                                        estado,
                                        estiloCentro);

                                numeroPeriodo++;
                            }
                        }

                        fila += 2;
                    }

                    fila++;
                }
            }
            // =====================================================
            // CONFIGURACIÓN FINAL
            // =====================================================
            hoja.createFreezePane(
                    0,
                    4);

            libro.write(baos);

            return baos.toByteArray();

        } catch (IllegalArgumentException e) {

            throw e;

        } catch (Exception e) {

            throw new ReportBuildException(
                    "No se pudo generar PeriodosVacaciones.xlsx",
                    e);
        }
    }
    // =====================================================================================
    // HELPERS PROPIOS DEL REPORTE
    // =====================================================================================

    private String formatearDecimal(Number valor) {

        if (valor == null) {
            return "0.00";
        }

        return String.format(
                java.util.Locale.US,
                "%.2f",
                valor.doubleValue());
    }

}