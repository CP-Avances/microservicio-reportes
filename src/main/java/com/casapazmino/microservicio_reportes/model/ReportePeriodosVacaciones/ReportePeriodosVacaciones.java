package com.casapazmino.microservicio_reportes.model.ReportePeriodosVacaciones;

import com.fasterxml.jackson.annotation.JsonIgnoreProperties;

import java.util.ArrayList;
import java.util.List;



public class ReportePeriodosVacaciones {

    // ============================================================
    // REQUEST PRINCIPAL
    // ============================================================

    @JsonIgnoreProperties(ignoreUnknown = true)
    public static class ReportePeriodosVacacionesRequest {

        private String usuario;
        private String empresa;
        private String fraseMarcaAgua;
        private String logoBase64;
        private String colorPrincipal;
        private String colorSecundario;

        private String criterio;
        private String estadoPeriodo;
        private Integer opcionBusqueda;

        private String formatoFecha;

        private List<GrupoPeriodoDTO> grupos = new ArrayList<>();

        public String getFormatoFecha() {
            return formatoFecha;
        }

        public void setFormatoFecha(String formatoFecha) {
            this.formatoFecha = formatoFecha;
        }

        public String getUsuario() {
            return usuario;
        }

        public void setUsuario(String usuario) {
            this.usuario = usuario;
        }

        public String getEmpresa() {
            return empresa;
        }

        public void setEmpresa(String empresa) {
            this.empresa = empresa;
        }

        public String getFraseMarcaAgua() {
            return fraseMarcaAgua;
        }

        public void setFraseMarcaAgua(String fraseMarcaAgua) {
            this.fraseMarcaAgua = fraseMarcaAgua;
        }

        public String getLogoBase64() {
            return logoBase64;
        }

        public void setLogoBase64(String logoBase64) {
            this.logoBase64 = logoBase64;
        }

        public String getColorPrincipal() {
            return colorPrincipal;
        }

        public void setColorPrincipal(String colorPrincipal) {
            this.colorPrincipal = colorPrincipal;
        }

        public String getColorSecundario() {
            return colorSecundario;
        }

        public void setColorSecundario(String colorSecundario) {
            this.colorSecundario = colorSecundario;
        }

        public String getCriterio() {
            return criterio;
        }

        public void setCriterio(String criterio) {
            this.criterio = criterio;
        }

        public String getEstadoPeriodo() {
            return estadoPeriodo;
        }

        public void setEstadoPeriodo(String estadoPeriodo) {
            this.estadoPeriodo = estadoPeriodo;
        }

        public List<GrupoPeriodoDTO> getGrupos() {
            return grupos;
        }

        public void setGrupos(List<GrupoPeriodoDTO> grupos) {
            this.grupos = grupos;
        }

        public Integer getOpcionBusqueda() {
            return opcionBusqueda;
        }

        public void setOpcionBusqueda(Integer opcionBusqueda) {
            this.opcionBusqueda = opcionBusqueda;
        }
    }

    // ============================================================
    // GRUPO SEGÚN CRITERIO DE BÚSQUEDA
    // ============================================================

    @JsonIgnoreProperties(ignoreUnknown = true)
    public static class GrupoPeriodoDTO {

        private String nombre;
        private String ciudad;
        private String sucursal;
        private String departamento;

        private List<EmpleadoPeriodoDTO> empleados = new ArrayList<>();

        public String getNombre() {
            return nombre;
        }

        public void setNombre(String nombre) {
            this.nombre = nombre;
        }

        public String getCiudad() {
            return ciudad;
        }

        public void setCiudad(String ciudad) {
            this.ciudad = ciudad;
        }

        public String getSucursal() {
            return sucursal;
        }

        public void setSucursal(String sucursal) {
            this.sucursal = sucursal;
        }

        public String getDepartamento() {
            return departamento;
        }

        public void setDepartamento(String departamento) {
            this.departamento = departamento;
        }

        public List<EmpleadoPeriodoDTO> getEmpleados() {
            return empleados;
        }

        public void setEmpleados(List<EmpleadoPeriodoDTO> empleados) {
            this.empleados = empleados;
        }
    }

    // ============================================================
    // EMPLEADO
    // ============================================================

    @JsonIgnoreProperties(ignoreUnknown = true)
    public static class EmpleadoPeriodoDTO {

        private String ciudad;
        private String sucursal;
        private String regimen;
        private String departamento;
        private String cargo;

        private String nombre;
        private String apellido;
        private String identificacion;
        private String codigo;
        private String rol;

        private String hora_trabaja;
        private String hora_estandar;

        private List<PeriodoVacacionDTO> periodos = new ArrayList<>();

        public String getCiudad() {
            return ciudad;
        }

        public void setCiudad(String ciudad) {
            this.ciudad = ciudad;
        }

        public String getSucursal() {
            return sucursal;
        }

        public void setSucursal(String sucursal) {
            this.sucursal = sucursal;
        }

        public String getRegimen() {
            return regimen;
        }

        public void setRegimen(String regimen) {
            this.regimen = regimen;
        }

        public String getDepartamento() {
            return departamento;
        }

        public void setDepartamento(String departamento) {
            this.departamento = departamento;
        }

        public String getCargo() {
            return cargo;
        }

        public void setCargo(String cargo) {
            this.cargo = cargo;
        }

        public String getNombre() {
            return nombre;
        }

        public void setNombre(String nombre) {
            this.nombre = nombre;
        }

        public String getApellido() {
            return apellido;
        }

        public void setApellido(String apellido) {
            this.apellido = apellido;
        }

        public String getIdentificacion() {
            return identificacion;
        }

        public void setIdentificacion(String identificacion) {
            this.identificacion = identificacion;
        }

        public String getCodigo() {
            return codigo;
        }

        public void setCodigo(String codigo) {
            this.codigo = codigo;
        }

        public String getRol() {
            return rol;
        }

        public void setRol(String rol) {
            this.rol = rol;
        }

        public String getHora_trabaja() {
            return hora_trabaja;
        }

        public void setHora_trabaja(String hora_trabaja) {
            this.hora_trabaja = hora_trabaja;
        }

        public String getHora_estandar() {
            return hora_estandar;
        }

        public void setHora_estandar(String hora_estandar) {
            this.hora_estandar = hora_estandar;
        }

        public List<PeriodoVacacionDTO> getPeriodos() {
            return periodos;
        }

        public void setPeriodos(List<PeriodoVacacionDTO> periodos) {
            this.periodos = periodos;
        }
    }

    // ============================================================
    // PERIODO DE VACACIONES
    // ============================================================

    @JsonIgnoreProperties(ignoreUnknown = true)
    public static class PeriodoVacacionDTO {

        private String observacion;

        private String fecha_inicio;
        private String fecha_final;
        private String fecha_desde;
        private String fecha_acreditar_vacaciones;

        private Double dias_iniciales;
        private Double saldo_transferido;
        private Double dias_cargados;

        private Integer anios_antiguedad;
        private Double dias_antiguedad;
        private Double dias_perdidos;

        private Double usados_dias_vacacion;
        private Double usados_antiguedad;

        private Double dias_vacacion;

        private Boolean estado;

        public String getObservacion() {
            return observacion;
        }

        public void setObservacion(String observacion) {
            this.observacion = observacion;
        }

        public String getFecha_inicio() {
            return fecha_inicio;
        }

        public void setFecha_inicio(String fecha_inicio) {
            this.fecha_inicio = fecha_inicio;
        }

        public String getFecha_final() {
            return fecha_final;
        }

        public void setFecha_final(String fecha_final) {
            this.fecha_final = fecha_final;
        }

        public String getFecha_desde() {
            return fecha_desde;
        }

        public void setFecha_desde(String fecha_desde) {
            this.fecha_desde = fecha_desde;
        }

        public String getFecha_acreditar_vacaciones() {
            return fecha_acreditar_vacaciones;
        }

        public void setFecha_acreditar_vacaciones(String fecha_acreditar_vacaciones) {
            this.fecha_acreditar_vacaciones = fecha_acreditar_vacaciones;
        }

        public Double getDias_iniciales() {
            return dias_iniciales;
        }

        public void setDias_iniciales(Double dias_iniciales) {
            this.dias_iniciales = dias_iniciales;
        }

        public Double getSaldo_transferido() {
            return saldo_transferido;
        }

        public void setSaldo_transferido(Double saldo_transferido) {
            this.saldo_transferido = saldo_transferido;
        }

        public Double getDias_cargados() {
            return dias_cargados;
        }

        public void setDias_cargados(Double dias_cargados) {
            this.dias_cargados = dias_cargados;
        }

        public Integer getAnios_antiguedad() {
            return anios_antiguedad;
        }

        public void setAnios_antiguedad(Integer anios_antiguedad) {
            this.anios_antiguedad = anios_antiguedad;
        }

        public Double getDias_antiguedad() {
            return dias_antiguedad;
        }

        public void setDias_antiguedad(Double dias_antiguedad) {
            this.dias_antiguedad = dias_antiguedad;
        }

        public Double getDias_perdidos() {
            return dias_perdidos;
        }

        public void setDias_perdidos(Double dias_perdidos) {
            this.dias_perdidos = dias_perdidos;
        }

        public Double getUsados_dias_vacacion() {
            return usados_dias_vacacion;
        }

        public void setUsados_dias_vacacion(Double usados_dias_vacacion) {
            this.usados_dias_vacacion = usados_dias_vacacion;
        }

        public Double getUsados_antiguedad() {
            return usados_antiguedad;
        }

        public void setUsados_antiguedad(Double usados_antiguedad) {
            this.usados_antiguedad = usados_antiguedad;
        }

        public Double getDias_vacacion() {
            return dias_vacacion;
        }

        public void setDias_vacacion(Double dias_vacacion) {
            this.dias_vacacion = dias_vacacion;
        }

        public Boolean getEstado() {
            return estado;
        }

        public void setEstado(Boolean estado) {
            this.estado = estado;
        }
    }
}