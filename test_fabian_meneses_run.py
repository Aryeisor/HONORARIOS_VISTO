from honorarios_app.specialties.medicina_interna.fabian_meneses import FabianMenesesVistos

input_path = r"C:\Users\GERENCIAFAC\Desktop\PRE-FABIAN_MENESES_ABRIL25.xlsx"
output_path = r"C:\Users\GERENCIAFAC\Desktop\SALIDA_FABIAN_MENESES.xlsx"

processor = FabianMenesesVistos(
    input_path=input_path,
    output_path=output_path,
)

processor.process()

print("Proceso terminado - FABIAN MENESES")