# Analizador de Accesos

Aplicación de escritorio para revisar cuentas, roles y datos de acceso de sistemas institucionales. Compara las cuentas que exporta cada sistema con las personas y cargos de SALAR, la información complementaria de Dominio y las reglas de la matriz de accesos. También genera un informe basado en plantilla, concilia SALAR con Dominio, revisa el directorio telefónico y convierte reportes PDF de ASFI y Síntesis a Excel.

El análisis señala diferencias y casos pendientes para revisión. Sus resultados son una ayuda de control: no ejecuta altas ni bajas en los sistemas institucionales.

## Funciones

La interfaz ofrece seis vistas principales:

| Área | Qué hace | Entradas principales |
| --- | --- | --- |
| **Analizar sistemas** | Compara uno o más sistemas seleccionados, internos o externos (ASFI/INFOCRED). Funciona también con un único sistema externo. Genera un Excel de análisis con resumen, observaciones, detalle y errores. | Matriz, SALAR, Dominio y TXT de al menos un sistema; temporales opcionales. |
| **Generar reporte** | Toma un Excel de análisis y rellena la plantilla institucional. Separa las revisiones SALAR-Matriz y Dominio-Matriz cuando la plantilla contiene ambas hojas. | Excel de análisis, `plantilla/plantilla informe.xlsx` y falsos positivos opcionales. |
| **Comparar matrices** | Compara los cargos y accesos de la hoja principal y detecta cambios celda por celda en las demás hojas. Permite ver los cambios o guardar un informe Excel. | Matriz anterior y matriz nueva (`.xlsx` o `.xlsm`). |
| **Comparar SGA con Matriz** | Muestra los cargos faltantes y valores distintos, ignora el orden de roles múltiples y muestra el total de cargos únicos de cada lista. | Filas copiadas desde Excel y pegadas con Ctrl+V en los cuadros SGA y Matriz. |
| **Telefonía** | Compara nombres y números entre Dominio y el inventario de internos de Isabel. Sugiere altas, bajas y revisiones de titularidad. | TXT de Dominio y TXT de internos Isabel. |
| **Conversores PDF a Excel** | Extrae usuarios y roles de ASFI o reconstruye operadores de Síntesis. | El PDF de ASFI o Síntesis con el formato esperado. |

En las vistas que generan archivos, primero se procesa la información y después se elige dónde guardar el Excel. Tras guardarlo, la vista limpia los archivos seleccionados. Los conversores PDF también muestran cuántas filas o registros se generaron.

### Comparar matrices

Selecciona la matriz anterior y la nueva. **Mostrar cambios** llena la tabla de la interfaz; **Generar reporte** crea un Excel con los cambios de `Matriz de Accesos` y de las demás hojas del libro. La comparación principal agrupa accesos relacionados con cargos, sistemas o carpetas, y la hoja de cambios adicionales conserva las referencias de celda y fila.

### Comparar SGA con Matriz

Copia desde Excel las filas de cargos de cada fuente y pégalas en los cuadros con **Ctrl+V**. La comparación muestra únicamente cargos que faltan en un lado o valores distintos; el orden de varios roles separados por coma o punto y coma no genera una diferencia. Junto a los resultados aparecen los totales de cargos únicos de SGA y Matriz. El engranaje permite agregar equivalencias, como `Habilitado = X` o dos nombres alternativos de un cargo; las reglas se guardan en las preferencias de la aplicación.

## Cómo se analiza el acceso

### Sistemas internos

La revisión parte de las personas de **SALAR**. Para cada sistema seleccionado, el programa lee su TXT y usa la clave configurada para relacionar cada cuenta con SALAR. Según el sistema, la clave puede ser login o correo. Las transformaciones configuradas del login —por ejemplo, quitar un prefijo— se usan para el cruce.

El cargo de la persona se busca en la matriz para obtener los accesos esperados. Luego se contrastan con lo encontrado en el sistema:

- Para sistemas con roles, compara los códigos esperados con los códigos encontrados. Los roles faltantes o adicionales producen una diferencia.
- **CIA** compara roles y organigrama.
- **Punto de Reclamo** informa estado en lugar de códigos de rol. Cuando la matriz espera acceso, un registro `Activo` se considera conforme; primero se filtran los registros `Inactivo`.
- **SRGNC** cruza principalmente por correo, puede usar el login de respaldo configurado y excluye el estado inactivo definido para ese sistema.
- Otros ajustes —como agrupar filas repetidas o normalizar códigos monetarios de PRESUPUESTO— se aplican solo a los sistemas que los necesitan.

Dominio complementa la revisión, no reemplaza SALAR como fuente principal:

En los TXT de personas, el correo literal `Null` se interpreta como un correo ausente. Esas filas no se cruzan ni generan altas automáticamente por ese valor.

1. Si una persona SALAR no tiene correo, se busca un nombre idéntico en Dominio. Solo una coincidencia única aporta el login y correo de Dominio; el cargo y los demás datos laborales siguen siendo de SALAR. Los nombres ambiguos quedan para revisión.
2. Si una cuenta del sistema no se encuentra en SALAR, se busca una identidad única en Dominio. Si aparece, el cargo de Dominio permite consultar la matriz y comparar el acceso; esa cuenta se clasifica como usuario externo. Si no aparece ni en SALAR ni en Dominio, se clasifica como baja pendiente de retirar.
3. Se recorren las personas de SALAR y las personas que solo están en Dominio para detectar accesos esperados sin cuenta. Si la matriz asigna acceso, se genera una observación de alta; si no lo asigna, no se crea esa alerta.

Los duplicados, cargos ambiguos en la matriz, formatos de rol desconocidos y coincidencias no únicas no se resuelven eligiendo una fila al azar: se registran como error o caso no evaluable.

### Accesos temporales

El Excel de accesos temporales es opcional. Sus columnas se pueden configurar. Si un acceso temporal aplica, ajusta el cargo (y oficina cuando corresponde) usado para consultar la matriz y reemplaza la observación ordinaria del campo evaluado.

- Si la asignación está vigente, se usa el cargo designado. Cuando las celdas de cargo actual y designado están marcadas, se consideran ambos.
- Si la fecha de inicio todavía no llegó, no se evalúa como temporal vigente.
- Si la fecha final ya venció, se vuelve a evaluar con el cargo de origen y puede aparecer como **Fin Acceso Temporal**.
- Para una persona sin cuenta, el cargo temporal también puede cambiar los accesos que se esperan al revisar un alta.

La configuración por sistema define cómo se reconocen sus columnas, roles, estado, claves y casos especiales. En la interfaz se puede ajustar desde los engranajes; esos valores se conservan en las preferencias de la aplicación.

### ASFI dentro del análisis combinado

ASFI se analiza con una lógica específica porque sus roles descriptivos deben traducirse a los códigos de la matriz:

1. Se agrupan las filas del TXT ASFI por correo y se reúnen todos los roles de cada cuenta.
2. La hoja `Codigos` de la matriz relaciona los roles ASFI del TXT con uno o más roles de matriz. La columna H de `Matriz de Accesos` contiene los accesos esperados por cargo.
3. El correo se cruza primero con SALAR y luego, ante una coincidencia única, con Dominio. Se comparan los roles traducidos con los esperados para el cargo.
4. También se buscan personas de SALAR o solo de Dominio que deberían tener roles ASFI pero no aparecen en el TXT, para señalar altas pendientes.

El archivo que consume el análisis ASFI es un **TXT** con correo, nombre y rol en los campos configurados. El conversor PDF ASFI, en cambio, produce un **Excel independiente** de correo, nombre y rol; ese Excel no se carga automáticamente como entrada del análisis.

### INFOCRED dentro del análisis combinado

INFOCRED utiliza el motor compartido de `src/sistemas_externos/comun.py`: agrupa por correo, obtiene el nombre y cargo desde SALAR o, si no encuentra a la persona allí, desde Dominio; traduce los roles TXT a roles de matriz y compara la expectativa por cargo. Su configuración está en `src/sistemas_externos/infocred.py`, separada de la de ASFI en `asfi.py`. Para el TXT actual se leen 17 campos: correo en el campo 7, rol en el campo 9 y estado en el campo 13. Se excluyen las filas cuyo estado es `BAJA`; luego se agrupan los roles restantes por correo.

La hoja `Codigos`, sección `Infocred` en la columna A, contiene la equivalencia de rol TXT en B a rol de matriz en C. También se acepta `lnfocred` con ele inicial, como aparece en la matriz vigente. La columna P de `Matriz de Accesos` contiene los roles esperados por cargo. INFOCRED puede cargarse junto con ASFI y los sistemas internos; genera sus propias hojas `Observaciones INFOCRED`, `Temporal INFOCRED`, `INFOCRED Detalle` e `INFOCRED Errores`.

### Conciliación SALAR-Dominio

Cuando se proporciona ambas fuentes, el análisis combinado agrega una comparación de sus registros. Busca parejas en este orden:

1. Login igual y único.
2. Correo igual y único para las filas aún sin pareja.
3. Nombre completo igual y único, únicamente cuando SALAR no tiene correo.

Para las parejas encontradas compara login, correo, nombre, cargo, oficina y gerencia. Las observaciones resumen diferencias de nombre o datos laborales; el detalle conserva también el método de coincidencia y los valores de ambas fuentes. En el reporte visible, los datos laborales proceden de SALAR y el login mostrado es el de Dominio cuando existe esa pareja.

Los registros solo en Dominio se clasifican aparte. Si se cargó la matriz, se marca si su cargo tiene correspondencia: los cargos sin matriz alimentan **Usuarios Externos**; las personas con cargo en matriz se revisan en **Reporte Dominio-Matriz**. También se pueden cargar SALAR anterior y accesos temporales para los análisis históricos y temporales.

### Hojas del Excel de análisis

El libro de revisión es la fuente para la opción **Generar reporte**. Sus hojas principales son:

- `Resumen`: archivos usados, cantidades por sistema, observaciones, casos no evaluables y errores.
- `Observaciones <Sistema>`: casos que requieren revisión para cada sistema. Si hay observaciones temporales, se agrega `Temporal <Sistema>` con cargos y fechas.
- `Detalle de comparación`: incluye también coincidencias conformes y casos que no se pudieron evaluar.
- `Errores de carga`: archivo, fila, campo afectado y descripción del problema.
- Si se cargó Dominio junto con SALAR: `Observaciones Dominio`, `Dominio Usuarios Temporales`, `Detalle SALAR-Dominio` y `Errores SALAR-Dominio`; `Historial SALAR-Dominio` aparece cuando se proporciona SALAR anterior.
- Si se cargó ASFI: `Observaciones ASFI`, `Temporal ASFI`, `Externos Detalle de comparación` y `Externos Errores de carga`.
- Si se cargó INFOCRED: `Observaciones INFOCRED`, `Temporal INFOCRED`, `INFOCRED Detalle` e `INFOCRED Errores`.

## Informe final

La opción **Generar reporte** no vuelve a analizar los TXT. Lee el Excel de análisis ya producido, adapta las distintas hojas a una estructura común y llena la plantilla `plantilla/plantilla informe.xlsx`.

- **Reporte Salar-Matriz** agrupa los casos asociados a SALAR.
- **Reporte Dominio-Matriz** agrupa los casos de personas solo en Dominio cuyo cargo tiene regla en la matriz.
- Una cuenta sin identidad en SALAR ni Dominio puede aparecer en ambos reportes para que no se pierda la baja pendiente.
- Las categorías se presentan como Altas, Accesos Temporales, Bajas, Fin Acceso Temporal, Roles u Otros, con filas agrupadas por sistema y conteos.
- Las hojas auxiliares organizan Usuarios Externos, Cargos Salar sin Matriz, Salar sin Dominio y errores de carga.
- Los usuarios externos de Dominio con diferencia de acceso pueden producir Altas o Roles en el reporte general según el valor esperado y encontrado.
- Los falsos positivos son opcionales. Solo se aplica una excepción si coinciden sistema, tipo, usuario/login, cargo y valores esperado/encontrado. La columna `Nombre` es opcional e informativa; no cambia la coincidencia. Las excepciones aplicadas quedan documentadas en la plantilla con el nombre proporcionado.

El Excel generado abre en **Reporte Salar-Matriz** y muestra las pestañas desde la primera hoja, aunque la plantilla se haya guardado mostrando hojas posteriores.

El informe deja vacías las celdas que representan ausencia de acceso o una cuenta aún no creada. El texto `Null` en el valor encontrado se conserva. En Punto de Reclamo, `Activo` puede satisfacer un acceso esperado representado por un código de la matriz. Los temporales conformes no se muestran como observaciones.

## Telefonía

Telefonía compara **nombre (campo 1), teléfono (11) y login (13)** de Dominio con **nombre (1) y teléfono (2)** de Internos. Los campos se pueden ajustar desde los engranajes. Dominio se agrupa por login para conservar separadas las cuentas con el mismo nombre. Un login sin nombre consistente o un registro sin login requiere revisión cuando no existe una coincidencia exacta de nombre y teléfonos.

En Internos se agrupan únicamente los nombres completos normalizados, ignorando acentos, mayúsculas y espacios. Por ejemplo, dos filas `Ana Lira | 123` y `Ana Lira | 321` se comparan como `123-321`. Los números se comparan como conjuntos: el orden, las repeticiones y los separadores `-` o `,` no generan diferencias. Las abreviaciones no se fusionan automáticamente.

La búsqueda prioriza el nombre completo, luego los nombres parciales cuyas palabras están todas presentes y, finalmente, una sola palabra con una letra diferente. Compartir únicamente algunos nombres o apellidos no basta. **Nombre completo y conjunto de teléfonos no vacíos idénticos = coincidencia confirmada (`Coincide`)**: esta regla se evalúa antes de las alertas por logins, homónimos, nombres genéricos o teléfonos compartidos. Los números de distintos logins no se combinan para confirmar una coincidencia. Los valores separados por `|` representan candidatos alternativos, no cuentas fusionadas.

- **Añadir a Dominio**: nombre completo coincidente con teléfono vacío en Dominio. También se sugiere cuando existe un solo candidato con una letra diferente (como Pérez/Peres), sin omisiones de palabras ni conflictos; el motivo pide verificar la escritura del nombre.
- **Actualizar teléfono en Dominio**: los conjuntos difieren; el detalle enumera los números faltantes y los que solo aparecen en Dominio.
- **Revisión manual**: nombres parciales, reordenados o aproximados, varios candidatos, homónimos con distintos logins, identidades incompletas o números compartidos con otro titular, cuando no se ha confirmado una coincidencia exacta de nombre y teléfonos.
- **Falso positivo**: el nombre coincide parcialmente y el conjunto de teléfonos no vacíos es idéntico, con un único candidato y sin conflictos de identidad o titularidad. Se conserva solo en el reporte.
- **Posible usuario baja**: no se encontró el nombre ni un candidato similar en Dominio. Requiere confirmar identidad y baja; estos archivos no prueban una baja histórica.
- **Nombre genérico**: áreas, agencias y servicios como «Operaciones Aiquile».
- **Añadir a Internos**: Dominio tiene un teléfono que falta en el registro de Internos, sin conflictos con otro titular.
- Los casos de la categoría **Sin teléfono** se omiten de la tabla y de todas las hojas del reporte.

**Mostrar análisis** presenta la tabla sin pedir guardar: categoría, nombre y login de Dominio, teléfonos de ambas fuentes, nombre de Internos y motivo. Incluye contadores y una opción para mostrar también las coincidencias. **Generar reporte** calcula la revisión y permite guardar un Excel con `Observaciones` e `Inventario completo`, incluyendo las filas de origen. **Limpiar archivos** vacía las entradas y los resultados. Ninguna acción modifica los TXT.

**Posible usuario baja**, **Nombre genérico** y **Falso positivo** aparecen únicamente en el Excel, incluso al activar las coincidencias en la tabla. Los contadores distinguen observaciones de la tabla y casos exclusivos del reporte. Si hay una coincidencia completa o parcial de nombre y falta el teléfono en Dominio, se resalta en amarillo toda la celda de ese teléfono, tanto en la tabla como en el Excel. `Inventario completo` incluye las coincidencias y los casos exclusivos del reporte, excluyendo la categoría `Sin teléfono`.

## Conversores PDF a Excel

### ASFI

El procesador usa `pdfplumber` y la posición de las palabras para localizar las columnas `SISTEMA`, `ROLES` y `FECHA ALTA`. Agrupa las filas por correo, extrae el nombre entre las etiquetas `Nombre` y `Doc. Ident.`, y recupera el texto dentro de la columna de roles. Las líneas de rol con fecha se agregan como roles nuevos; fragmentos cercanos sin fecha pueden completar el rol anterior. No requiere un catálogo de roles conocido.

El Excel resultante contiene la hoja `Roles ASFI` con columnas `Correo`, `Nombre` y `Rol`. Cada rol ocupa una fila; usuarios sin roles se conservan con el rol vacío. Por eso, el contador que muestra la interfaz cuenta filas/roles y no personas únicas.

### Síntesis

El procesador extrae el texto de las páginas, elimina encabezados y separadores, identifica registros mediante un patrón de códigos y separa campos como CIU, entidad, agencia, código, teléfono, nombre, rol, cuenta única y estado. El Excel contiene la hoja `Operadores`.

Este procesador depende del orden y formato de los registros y de una lista fija de roles conocidos. Un rol nuevo o un cambio en el PDF puede requerir actualizar esa lista o el patrón. Los registros cuyo nombre quede vacío se descartan.

## Entradas y configuración predeterminada

Los TXT institucionales se leen delimitados por `|`. Los lectores reconocen UTF-8, Windows-1252 y Latin-1 y validan la cantidad de campos configurada. La interfaz permite cambiar las posiciones desde los engranajes; las columnas de los reportes pueden variar, así que confirma los campos antes de procesar archivos nuevos.

Valores iniciales de personas:

| Fuente | Campos del TXT | Nombre | Cargo | Login | Datos adicionales |
| --- | ---: | --- | ---: | ---: | --- |
| SALAR | 20 | campos 1–5 | 17 | 20 | oficina 15, gerencia 14, correo 19, carnet 7 |
| Dominio | 13 | campo 1 | 4 | 13 | oficina 10, gerencia 3, correo 5 |

Los sistemas internos configurados son:

| Sistema | Columna de acceso en matriz | Regla destacada |
| --- | --- | --- |
| ArgosAPX | R | Roles; `Null` se interpreta como ausencia de roles. |
| ArgosNet | S | Roles; `Null` se interpreta como ausencia de roles. |
| BDPSAM | W | Ajusta el prefijo configurado del login. |
| CIA | AA y AB | Compara roles y organigrama. |
| FG | X | Ajusta el prefijo y sufijo configurados del login. |
| SEGA | Z | Comparación por roles. |
| SRGNC | AO | Cruce por correo con login de respaldo; ignora el estado `INA`. |
| PRESUPUESTO | BD | Agrupa roles por login y normaliza códigos con formato monetario. |
| Punto de Reclamo | AD | Compara existencia y estado, no códigos de rol. |

La matriz interna usa por defecto la hoja `Matriz de Accesos` y el cargo en la columna B. ASFI consulta la columna H e INFOCRED la columna P para sus accesos. Ambos usan la hoja `Codigos` para traducir roles TXT a roles de matriz; las columnas y sección son configurables.

## Instalación y ejecución

Para preparar el proyecto en otra computadora Windows necesitas Git y Python 3.11 o posterior. La plantilla institucional y los recursos gráficos están incluidos en el repositorio. Los archivos de trabajo institucionales, matrices, TXT y PDF no se publican en Git; cópialos a la computadora destino desde su ubicación autorizada.

### Windows (PowerShell)

Desde la carpeta del proyecto, crea un entorno de Python e instala las dependencias:

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Inicia la interfaz:

```powershell
.\.venv\Scripts\python.exe interfaz.py
```

Si prefieres activar el entorno primero, ejecuta estos comandos desde la raíz del proyecto:

```powershell
.\.venv\Scripts\Activate.ps1
python interfaz.py
```

Para generar el ejecutable de Windows:

```powershell
py -3 ejecutable.py
```

Con el entorno `.venv` activado, también puedes generarlo con:

```powershell
python ejecutable.py
```

El script instala las dependencias de compilación en `.venv-build-windows` y deja el ejecutable en `dist/AnalizadorDeAccesos.exe`. Para abrirlo:

```powershell
.\dist\AnalizadorDeAccesos.exe
```

El ejecutable se puede iniciar desde la consola con `.\dist\AnalizadorDeAccesos.exe`, aunque `.venv` esté activado; no necesita usar el Python del entorno.

La compilación necesita `plantilla/plantilla informe.xlsx` y los recursos de `assets/`; deben estar presentes en el proyecto. La plantilla también se incluye dentro del ejecutable.

