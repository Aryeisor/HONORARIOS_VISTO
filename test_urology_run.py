from honorarios_app.specialties.urology import UrologyVistos

input_path = r"C:\Users\GERENCIAFAC\Desktop\PRE_UROLOGY_ENERO2026.xlsx"
output_path = r"C:\Users\GERENCIAFAC\Desktop\PRE_UROLOGY_ENERO2026_PROCESADO2.1.xlsx"

processor = UrologyVistos(
    input_path=input_path,
    output_path=output_path,
)

processor.process()

print("Proceso terminado")