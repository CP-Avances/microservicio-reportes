package com.casapazmino.microservicio_reportes.model.NovedadesTimbres;

import com.fasterxml.jackson.annotation.JsonIgnoreProperties;
import lombok.Getter;
import lombok.NoArgsConstructor;
import lombok.Setter;

@Getter
@Setter
@NoArgsConstructor
@JsonIgnoreProperties(ignoreUnknown = true)
public class TimbreDTO {

    private String fechaServidor;
    private String horaServidor;

    private String id_reloj;

    private String origen;
    private String tipoAutenticacion;

    private String accion;

    private String novedad;
    private String detalleConexion;

    private String observacion;
    private String novedadesGenerales;

    private String latitud;
    private String longitud;

    private String imagenUrl;
}