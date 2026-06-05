from honorarios_app.specialties.medicina_interna.consultorio_lamar import ConsultorioLamarVistos


class MarcosGarciaVistos(ConsultorioLamarVistos):
    """
    Medicina Interna - MARCOS GARCIA

    Misma lógica de CONSULTORIO LAMAR y FABIAN MENESES:
    - SIN NOMBRE:
        Se toman los registros donde IDENTIFICACION PACIENTE y
        NOMBRE PACIENTE/PACIENTE estén vacíos.
    - ANULADOS:
        Mismo No FAC + NOMBRE PACIENTE + PROCEDIMIENTO + FECHA DEL SERVICIO,
        con saldo positivo y negativo que sumen 0.
    - DUPLICADOS:
        1) Mismo No FAC + NOMBRE PACIENTE + PROCEDIMIENTO + FECHA DEL SERVICIO.
        2) Además, mismo paciente + mismo día, aunque cambie el procedimiento;
           se conserva el de MENOR VALOR y los demás van a DUPLICADOS.
    - PRE:
        Registros que están en sheet(2) y también en RELACION MEDICO.
    - PENDIENTES X FACT:
        Registros que están en RELACION MEDICO y no están en sheet(2).
    - sheet(2) pero no en RELACION MEDICO:
        No entra en PRE ni en PENDIENTES.
    - RELACION MEDICO:
        Se exporta con su cuadro final de control.
    - PRE y PENDIENTES X FACT:
        Mantienen el mismo estilo, formato y orden de CONSULTORIO LAMAR.
    """

    doctor_name = "MARCOS GARCIA"