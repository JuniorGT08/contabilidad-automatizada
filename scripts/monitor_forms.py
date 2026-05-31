import time
import subprocess
from datetime import datetime

print("MONITOR CONTABILIDAD INICIADO")

while True:

    try:

        print(f"\n[{datetime.now()}] Ejecutando proceso...")

        subprocess.run(
            ["python", "main_contabilidad.py"],
            cwd=r"D:\CONTABILIDAD_AUTOMATIZADA\scripts"
        )

        print("Proceso terminado correctamente.")

    except Exception as e:

        print("ERROR:", e)

    # Espera 60 segundos
    time.sleep(60)