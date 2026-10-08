package com.casapazmino.microservicio_reportes.controller;

import com.casapazmino.microservicio_reportes.model.NovedadesTimbres.ReporteNovedadesTimbresRequest;
import com.casapazmino.microservicio_reportes.service.ReporteNovedadesTimbresService;

import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;

@RestController
@RequestMapping("/api/reporte/novedades-timbres")
public class ReporteNovedadesTimbresController {

    @Autowired
    private ReporteNovedadesTimbresService service;

    // ===================== PDF =====================
    @PostMapping(value = "/pdf", consumes = MediaType.APPLICATION_JSON_VALUE, produces = MediaType.APPLICATION_PDF_VALUE)
    public ResponseEntity<byte[]> generarPdf(
            @RequestBody ReporteNovedadesTimbresRequest request) {
        try {

            byte[] bin = service.generarReportePDF(request);

            if (bin == null) {
                return ResponseEntity
                        .status(500)
                        .build();
            }

            return ResponseEntity.ok()
                    .contentType(MediaType.APPLICATION_PDF)
                    .header(
                            HttpHeaders.CONTENT_DISPOSITION,
                            "attachment; filename=NovedadesTimbres.pdf")
                    .header(
                            HttpHeaders.CACHE_CONTROL,
                            "no-store")
                    .header(
                            HttpHeaders.PRAGMA,
                            "no-cache")
                    .header(
                            HttpHeaders.EXPIRES,
                            "0")
                    .body(bin);

        } catch (IllegalArgumentException e) {

            return ResponseEntity
                    .badRequest()
                    .build();

        } catch (Exception e) {

            return ResponseEntity
                    .status(500)
                    .build();
        }
    }

    // ===================== XLSX =====================
    @PostMapping(value = "/xlsx", consumes = MediaType.APPLICATION_JSON_VALUE, produces = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    public ResponseEntity<byte[]> generarXlsx(
            @RequestBody ReporteNovedadesTimbresRequest request) {

        try {

            byte[] bin = service.generarReporteXLSX(request);

            if (bin == null) {
                return ResponseEntity
                        .status(500)
                        .build();
            }

            return ResponseEntity.ok()
                    .contentType(
                            MediaType.parseMediaType(
                                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                    .header(
                            HttpHeaders.CONTENT_DISPOSITION,
                            "attachment; filename=NovedadesTimbres.xlsx")
                    .header(
                            HttpHeaders.CACHE_CONTROL,
                            "no-store")
                    .header(
                            HttpHeaders.PRAGMA,
                            "no-cache")
                    .header(
                            HttpHeaders.EXPIRES,
                            "0")
                    .body(bin);

        } catch (IllegalArgumentException e) {

            return ResponseEntity
                    .badRequest()
                    .build();

        } catch (Exception e) {

            return ResponseEntity
                    .status(500)
                    .build();
        }
    }
}