from Guardar_Archivos import guardar_arch_correo
import exportar_datos_trim as edtrim
from pathlib import Path
ruta = Path(Path.home(), r"OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\LayoutsNacional\2026\AJUSCO\LayOut_Nacional_07012026.xlsx")
archivos_coyoacan = [ruta]
edtrim.importar_archivos_Trim_xlwns(archivos_coyoacan)
