from honorarios_app.specialties.nefrologia import NefrologiaVistos

input_path = r"C:\Users\GERENCIAFAC\Desktop\PRE AUTO ATANEL FEB2026.xlsx"
output_path = r"C:\Users\GERENCIAFAC\Desktop\PEDIR_FACT_FEB26.xlsx"

processor = NefrologiaVistos(
    input_path=input_path,
    output_path=output_path,
)

processor.process()

print("Proceso terminado")