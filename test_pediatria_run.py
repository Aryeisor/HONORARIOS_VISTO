from honorarios_app.specialties.pediatria import PediatriaVistos

input_path = r"C:\Users\GERENCIAFAC\Desktop\PRE_DR.EDER_ENE2026.xlsx"
output_path = r"C:\Users\GERENCIAFAC\Desktop\PRE_PEDIATRIA_ENERO2026_PROCESADO1.9.xlsx"

processor = PediatriaVistos(
    input_path=input_path,
    output_path=output_path,
)

processor.process()

print("Proceso terminado")