from honorarios_app.specialties.neumologia import NeumologiaVistos

input_path = r"C:\Users\USUARIO\Desktop\PRE_FEB_MORENO.xlsx"
output_path = r"C:\Users\USUARIO\Desktop\PEDIR_FACT_DR.MORENO_FEB263.xlsx"

processor = NeumologiaVistos(
    input_path=input_path,
    output_path=output_path,
)

processor.process()

print("Proceso terminado")