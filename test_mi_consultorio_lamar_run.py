from honorarios_app.specialties.medicina_interna.consultorio_lamar import ConsultorioLamarVistos

input_path = r"C:\Users\GERENCIAFAC\Desktop\PRE_CONSULTORIO_LAMAR_ABRIL2025.xlsx"
output_path = r"C:\Users\GERENCIAFAC\Desktop\SALIDA_CONSULTORIO_LAMAR1.xlsx"

processor = ConsultorioLamarVistos(
    input_path=input_path,
    output_path=output_path,
)

processor.process()

print("Proceso terminado - CONSULTORIO LAMAR")