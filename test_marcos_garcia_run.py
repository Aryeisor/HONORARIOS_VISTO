from honorarios_app.specialties.medicina_interna.marcos_garcia import MarcosGarciaVistos

input_path = r"C:\Users\GERENCIAFAC\Desktop\PRE_MARCOS_GARCIAS_ABRIL2025.xlsx"
output_path = r"C:\Users\GERENCIAFAC\Desktop\SALIDA_MARCOS_GARCIA.xlsx"

processor = MarcosGarciaVistos(
    input_path=input_path,
    output_path=output_path,
)

processor.process()

print("Proceso terminado - MARCOS GARCIA")