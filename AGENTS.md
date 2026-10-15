# AGENTS.md

## Objetivo del proyecto

**Automatizar** el flujo desde el correo hasta los libros de control, para **reducir trabajo manual** y mantener **datos consistentes** en:

1. **`CONCENTRADO ANUAL MENSAJERIA ASF 2026.xlsm`** — control operativo de envíos: descarga y validación de layouts del día, normalización de textos (nombres, direcciones, abreviaturas) e inserción de las filas necesarias con el formato que exige el concentrado (vía xlwings), respetando el orden de procesamiento Ajusco → Coyoacán cuando aplica.
2. **`Directorio Nacional 2025.xlsx`** — registro maestro de destinatarios: agregar **solo** los registros cuyo campo **`NOMBRES`** aún no aparece en el directorio, para revisión administrativa posterior.
3. Persistir el **estado diario**, realizando reintentos incrementales si falta algún layout e identificar archivos **del dia** leyendo la fecha en el excel de los layouts y mantiene el **consolidado por sede** como respaldo de procesamiento.

**En una frase:** sustituir la transcripción manual por un pipeline confiable desde el correo hasta el concentrado anual y el directorio nacional, ahorrando tiempo, reduciendo errores y acelerando el control de envíos y la cotización a domicilios.

---

## Contexto de negocio

La empresa realiza **mensajería de documentos** hacia distintas instituciones gubernamentales de la República Mexicana. El cliente de este flujo es la **ASF** (Auditoría Superior de la Federación).

Cada día las sedes **Ajusco** y **Coyoacán** generan un **layout** en Excel con los datos crudos del envío (remitente, destinatario, destino, volante, etc.). El dato crítico para operación es el **destinatario** y su **domicilio**: con ellos se lleva el control de envíos en el concentrado anual y se puede **cotizar** el servicio al domicilio correspondiente.

**Antes:** se esperaba el layout en **papel** o se usaban **fotos de los sobres** al recibirlos; alguien **transcribía a mano** esos datos al Excel. Era lento, propenso a errores y retrasaba el control de envíos y las cotizaciones.

**Ahora:** las sedes envían el layout por **correo** (adjunto Excel), lo que permite pasar al sistema los datos que ya vienen digitados y evitar la transcripción desde papel o imágenes.

Hoy **no existe un directorio único y confiable** de todas las personas a las que se ha enviado documentación; el área administrativa revisa y valida los destinatarios que se van incorporando.

---

## Aprendizaje
La IA debe priorizar el aprendizaje del desarrollador.

Siempre que proponga una decisión técnica relevante debe explicar:

- Qué problema resuelve.
- Por qué se eligió esa solución.
- Qué alternativas existen.
- Cuándo convendría elegir otra alternativa.

La IA debe actuar como mentor técnico y no solamente como generador de código.

---

## Stack Tecnológico

- Python 3.14
- **pandas** — lectura, limpieza y transformación de layouts (DataFrames)
- **openpyxl** — lectura de Excel y escritura aplicacion de estilos
- **xlwings** — automatización de Excel con extension `.xlsm` estilo VBA
- **pywin32** (`win32com.client`) — integración con **Microsoft Outlook** (descarga de adjuntos)
- **Microsoft Excel** y **Microsoft Outlook** (instalados en Windows; requeridos en tiempo de ejecución)
- Biblioteca estándar de Python usada en el flujo: `pathlib`, `json`, `datetime`, `re`, `os`, `gc`, `traceback`, `glob`

---

## Arquitectura

### Por qué esta estructura

Hoy `Guardar_Archivos.py` concentra orquestación, Outlook, pandas, xlwings, estado JSON y rutas hardcodeadas. Eso dificulta pruebas, cambios de configuración y evolución del flujo. La arquitectura objetivo **separa responsabilidades** (SRP), **centraliza configuración**, **aísla** integraciones Windows/Office en servicios y deja **pipelines pandas** en procesadores reutilizables. El **workflow** describe el caso de uso diario sin mezclarlo con detalles de COM o Excel. `AutoLayouts/` permanece como **legacy** durante la migración para no romper ejecuciones actuales.

| Capa / carpeta | Motivo |
| ---------------- | ------ |
| `main.py` + `workflows/` | Un solo punto de entrada (`python -m autolayouts`) y pasos del flujo legibles (equivalente a `flujo_completo`). |
| `config/` | Rutas, cuenta Outlook y campaña anual fuera del código; cambiar entorno sin tocar lógica. |
| `models/` | Contrato explícito del JSON de estado y del origen Ajusco/Coyoacán. |
| `services/` | Email, Excel (xlwings) y estado: side effects y COM en un solo lugar, mockeable en tests. |
| `processors/` | Transformaciones puras sobre DataFrames (testeables sin Outlook ni Excel). |
| `repositories/` | Lectura/escritura de archivos y acceso a datos del directorio, separado de reglas de negocio. |
| `utils/` / `exceptions/` | Fechas unificadas y errores de dominio (fail fast). |
| `tests/` + `fixtures/` | Validar limpieza, validación de origen y estado sin máquina de producción. |
| `docs/` | Diagramas y decisiones que no caben en comentarios del código. |
| `AutoLayouts/` (legacy) | Wrappers o re-exports hasta deprecar `Guardar_Archivos.py`. |

### Estructura de carpetas (objetivo)

```
AutomatizaciónLayouts/
├── autolayouts/                    # paquete principal
│   ├── __init__.py
│   ├── main.py                     # único entry: python -m autolayouts
│   ├── config/
│   │   ├── settings.py             # rutas, cuenta, año campaña (env/YAML)
│   │   └── paths.py                # resolución Path.home() + overrides
│   ├── models/
│   │   ├── daily_state.py          # schema del JSON de estado
│   │   └── layout_origin.py        # AJUSCO | COYOACAN
│   ├── services/
│   │   ├── email_service.py        # guardar_arch_correo
│   │   ├── state_manager.py        # crear/cargar/guardar + idempotencia
│   │   └── excel_service.py        # xlwings directorio + concentrado
│   ├── processors/
│   │   ├── header_finder.py        # lp.encontrar_encabezado
│   │   ├── date_in_workbook.py     # lp.encontrar_archivos_hoy + normalizar_fecha única
│   │   ├── directorio_transform.py # trabajar_dfs + quitar_cp/extraer_datos
│   │   ├── trim_transform.py       # trabajar_dfs_para_trim (desde exportar_datos_trim)
│   │   ├── consolidate.py          # concat por sede + export consolidados
│   │   └── text_normalization.py   # wrapper sobre remplazar_valores
│   ├── repositories/
│   │   ├── layout_files.py         # guardar/leer paths COYOACAN/AJUSCO
│   │   └── directorio_repository.py# read NOMBRES, append vía excel_service
│   ├── workflows/
│   │   └── daily_layout_workflow.py# flujo_completo desglosado en pasos
│   ├── utils/
│   │   └── dates.py
│   └── exceptions/
│       └── automation_errors.py
├── AutoLayouts/                    # LEGACY: re-export o thin wrappers durante migración
│   └── Guardar_Archivos.py         # deprecado → llama a workflows.daily_layout_workflow
├── docs/
│   ├── architecture.md
│   └── flujo-diario.md
└── tests/
    ├── fixtures/                   # xlsx mínimos
    ├── test_directorio_transform.py
    ├── test_validar_origen.py
    └── test_state_manager.py
```

**Estado actual:** el código productivo sigue en `AutoLayouts/` (`Guardar_Archivos.py`, `Limpieza_df_con_pandas.py`, `exportar_datos_trim.py`, `remplazar_valores.py`). La carpeta `autolayouts/` y los módulos anteriores se implementan de forma incremental; la IA debe preferir la estructura objetivo en código nuevo y mover lógica legacy sin cambiar comportamiento en cada paso.


## Reglas Generales de Desarrollo

Aplicar clean code haciendo el código fácil de leer, entender y modificar.

crear nueva funcionalidad y luego pulirla siguiendo estas recomendaciones que se presentan a continuación

### Programa en inglés

Es el idioma universal ya que los lenguajes de programación están en inglés.
La mayoria del código escrito está en inglés.
Usar el inglés sin vocabulario complicado haciendo que cualquier desarrollador lo entienda

### Nombres significativos
aplica para todo lo que se llegue a nombrar:

- Variables, funciones, argumentos, clases, métodos .
- Clases, paquetes
- Ficheros y directorios.
- Ficheros de despliegue

ahora te proporciono ejemplos:\
    - Variables: Nombres que revelen intención ejemplo:
        ```python
        # correcto 
        day_of_birth: int
        month_of_birth: int
        year_of_birth: int

        # no correcto
        d # Day
        m # Month
        y # Year
        ```
    existe un caso en el que si se pueden declarar variables de una sola letra que es en los bucles como i, j y k normales al realizar un bucle

    - Evitar desinformación ejemplo:
        ```python
        # ¿Encuentras la diferencia?

        """
        clase demasiado larga sin aportar valor
        aportando confusion es:
            1) complicado buscar estas clases
            2) conplicado identificar las clases que se llaman de esta forma
        """
        class ServiceForEfficientUpdateMysqlDatabase:
            pass

        class ServiceForEfficientBackupMysqlDatabase:
            pass
        
        """
        ¿ cuál es la diferencia entre data e info?
        """
        class ProductData:
            pass

        class ProductInfo:
            pass
        ```
        - Usar nombres pronunciables: Los nombres deben ser fáciles de buscar ejemplo:
        ```python
        
        # Incorrecto
        class InfRcrd:
            def __init__(self, nm, snm):
                self._nm = nm
                self._snm = snm

        # Correcto
        class Employee:
            def __init__(self, name: str, surname: str):
                self._name = name
                self._surname = surname
        
        # Es mucho mejor elegir un nombre muy largo a uno que no deja claro su significado

        lst_used_name = "Espancho"
        least_used_name = "Patrotlo"
        
        ```

    - Nombres de clases y métodos
        - Los nombres de las clases deben ser un nombre o un conjunto de nombres, no deberían ser verbos.
        - Los nombres de los métodos deberían ser verbos, 
        indicando una acción.
        - No llamar a una clase CreateEmployee, ni a un método EmployeeName(), por ejemplo:
        ```python
        from datetime import date

        class DateParser:

            def parse(date: date):
                pass

        ```
    - Añadir contexto que aporte significado
        - Variables first_name, last_name, street, house_number, city, state, zip_code.
        - Estando juntas, es obvio que se trata de una dirección.
        - Añadir prefijo addr para aportar información.
        - user.get_first_name() vs user.get_addr_first_name()

### Funciones

- Pequeñas. Muy pequeñas.
- Hacen una sola cosa. ejemplo:
    ```python
    # Incorrecto
    def read_numbers_from_file_and_calculate_total(file_url: str) -> int:
        with open(file, mode='r') as file:
            numbers = file.readlines()

        total = 0
        for number_string in numbers:
            total += int(number_string.strip())
        
        return total
    
    # Correcto
    MONTHLY_SALES_FILE_PATH = "monthly_sales.txt"

    def get_monthly_sales() -> int:
        sales = read_numbers_from_file(MONTHLY_SALES_FILE_PATH)
        return calculate_summatory(sales)
    
    def read_numbers_from_file(file_path: str) -> list[str]:
        with open(file_path, mode="r", encoding="utf-8") as file:
            return file.readlines()
    
    def calculate_summatory(values: list[str]) -> int:
        return sum(int(value.strip()) for value in values)

    ```
    La función get_monthly_sales() se encuentra en un nivel de abstracción superior a las otras dos que su nivel de abstracción más bajo por que realizan acciones de más bajo nivel es necesario que asi como se van llamando las funciones se vayan acomodando para su fácil lectura, por ejemplo al ejecutar la función read_numbers_from_file() esta se encuentra inmediatamente abajo para su fácil encuentro y lectura.

- Nivel de abstracción único ejemplo:
    ```python
    # Incorrecto
    class Person:
        def drive(self, car: Car):
            car.open_door()
            car.set_driver(self)
            car.get_battery().connect()
            car.get_engine().start()

    # Correcto
    class Car:
        def __init__(battery: Battery, engine: Engine):
            self.battery = battery
            self.engine = engine
        
        def start(self):
            self.battery.connect()
            self.engine.start()
        
    class Person:
        def drive(self, car: Car):
            car.open_door()
            car.set_driver(self)
            car.start()

    
    ```
- Reciben pocos argumentos. ejemplo:
    - Se deben evitar funciones con más de 3 argumentos.
    - Un gran número de argumentos suele indicar una mala encapsulación.
    ```python
    # Incorrecto
    def create_user(user_name: str, password: str, first_name: str, 
                    last_name: str, address: str):
        pass
    
    def createCircle(x: float, y: float, radius: float):
        pass
    
    # Correcto
    def create_user(user_form_data: UserFormData):
        pass

    def create_circle(center: Point, radius: float):
        pass

    ```

- No tienen efectos secundarios.
- Devuelven excepciones en lugar de códigos de error
    - las buenas funciones devuelven exepciones en lugar de códigos de error
    - Si devuelves códigos de error, debes tratarlo al momento, con exepciones no.\
ejemplo incorrecto:
    ```python
    def restore_last_database_backup() -> None:
        if backup_current_data() == "OK":
            backup = get_last_backup()
            if backup.restore() == "OK":
                logger.log("Backup restored")
            else:
                logger.log("Error restoring backup")
        else:
            logger.log(
                "Could not backup current data. Restore backup canceled"
            )
        

    ```
    - Utilizar excepciones te permite tener el camino de ejecución correcto separado del camino de errores.\
    ejemplo correcto:

    ```python
    def safely_restore_last_database_baskup() -> None:
        try:
            backup_current_data()
            backup = get_last_backup()
            backup.restore()
            logger.info("Backup restored")
        
        except CreateBackupException as exc:
            logger.error(
                f"Could not backup current data. Restore backup canceled. Error: {exc}"
            )

        except RestoreBackupException as exc:
            logger.error(
                f"Error restoring backup. Error: {exc}"
            )
    
    # Todavía mejor
    def safely_restore_last_database_backup() -> None:
    try:
        restore_last_database_backup()

    except CreateBackupError:
        logger.error(
            "Could not backup current data. Restore backup canceled."
        )

    except RestoreBackupError:
        logger.error(
            "Error restoring backup"
        )
    
    def restore_last_database_backup() -> None:
        backup_current_data()
        backup = get_last_backup()
        backup.restore()

    ```

### Comentarios
El buen código no necesita comentarios
 - Añadir comentarios solo cuando sea estrictamente necesario.
 - Son muy complicados de mantener. El código cambia muy rápido, y los comentarios quedan desactualizados rápidamente.
 - Si el código tiene muchos comentarios, puede ser por dos razones:
    1. El código no se entiende => Refactorización.
    2. Los comentarios son obvios => Eliminar comentarios (no aportan nada)
Ejemplos de malos comentarios:
    ```python
    
    # check if password is secure
    if (password != None and password.length > 9 and password.contains(username)):
        pass
    
    if (is_secure(password)):
        pass
    
    ```
    En el ejemplo la condición dentro del if hay que analizarla para entenderla y se elimina encapsulando en una función con is_secure()
    Mas ejemplos:
        ```python
        
        from datetime import date

        # clase incorrecta
        class Event:
            def __init__(self) -> None:
                self.date: str = "" # The date as string
        
        # clase incorrecta se desactualizo el comentario
        class Event:
            def __init__(self) -> None:
                self.date: date = date.today() # The date as string

        ```
    Escribir comentarios lleva tiempo y es tiempo que podemos invertir en cosas más productivas como mejorar el código en otras partes, ademas si el código esta lleno de comentarios hay comentarios importantes que se pierden en la jungla de comentarios obvios. Último ejemplo:
        ```python

        def calculate_total_price(products: list[float]) -> float:
            total = sum(products)

            # total = 0
            # for product in products:
            #     total += product

            return total

        ```
    Nunca dejes comentado código qeu ya no se está utilizando.. ¡ Para algo tenemos el software de control de versiones!

    Buenos comentarios

    ```python
    """En el caso de regex o expresiones regulares si es buena práctica realizar un comentario por que si no el programador tendria que descifrar cada grupo"""
    import re

    # Matches dates in format 17-01-2021 18:03:45
    is_valid = bool(
        re.fullmatch(
            r"(\d{2})-(\d{2})-(\d{4}) (\d{2}):(\d{2}):(\d{2})",
            date,
        )
    )

    # TODO: Expect this method to change when the client changes auth API
    def login(user: User) -> None:
        pass

    # TODO: Replace mock service with real implementation.

    # TODO: Remove this workaround after API v2 migration.

    # FIXME: Raises an error when the user has no permissions.

    # HACK: Temporary solution until Redis cache is implemented.
    ```






