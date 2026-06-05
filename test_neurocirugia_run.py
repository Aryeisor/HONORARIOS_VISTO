from honorarios_app.specialties.neurocirugia import NeurocirugiaVistos

input_path = r"C:\Users\GERENCIAFAC\Desktop\PRE_DR.GOMEZ_DIC25_N.xlsx"
output_path = r"C:\Users\GERENCIAFAC\Desktop\PRE_NEUROCIRUGIA_DIC2025_PROCESADO.2.2.xlsx"

processor = NeurocirugiaVistos(
    input_path=input_path,
    output_path=output_path,
)

processor.process()

print("Proceso terminado")