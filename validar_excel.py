import os
import sys
from data_utils import cargar_datos, validar_datos

errores = validar_datos(cargar_datos(os.path.join(os.path.dirname(__file__), "SafeWork360_Evaluaciones.xlsx")))
if errores:
    print("Excel inválido:", *errores, sep="\n- ")
    sys.exit(1)
print("Excel válido")