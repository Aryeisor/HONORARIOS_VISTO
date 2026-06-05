from honorarios_app.specialties.medicina_interna.consultorio_lamar import ConsultorioLamarVistos


class FabianMenesesVistos(ConsultorioLamarVistos):
    """
    Medicina Interna - FABIAN MENESES

    Misma lógica de CONSULTORIO LAMAR:
    - SIN NOMBRE: se toma desde base_mi.py cuando IDENTIFICACION PACIENTE
      y NOMBRE PACIENTE/PACIENTE están vacíos.
    - ANULADOS: mismo No FAC + NOMBRE PACIENTE + PROCEDIMIENTO + FECHA DEL SERVICIO,
      con saldo positivo y negativo que sumen 0.
    - DUPLICADOS:
        1) mismo No FAC + NOMBRE PACIENTE + PROCEDIMIENTO + FECHA DEL SERVICIO.
        2) además, mismo paciente + mismo día, aunque cambie el procedimiento;
           se conserva el de MENOR VALOR y los demás van a DUPLICADOS.
    - PRE: registros que están en sheet(2) y también en RELACION MEDICO.
    - PENDIENTES X FACT: registros que están en RELACION MEDICO y no están en sheet(2).
    - sheet(2) pero no en RELACION MEDICO: no entra en PRE ni en PENDIENTES.
    - PRE y PENDIENTES X FACT mantienen el mismo estilo y lógica de CONSULTORIO LAMAR.
    """

    doctor_name = "FABIÁN MENESES"