from honorarios_app.specialties.cardiosync import CardiosyncVistos

input_path = r"C:\Users\GERENCIAFAC\Desktop\PREAUTO_ELECTRO_AGOSTO2025.xlsx"
output_path = r"C:\Users\GERENCIAFAC\Desktop\PRE_CARDIOSYNC_DIC2025_PROCESADO_3.xlsx"

processor = CardiosyncVistos(
    input_path=input_path,
    output_path=output_path,
)

processor.process()

print("Proceso terminado")