# Control Biométrico

Al iniciar `py .\\main.py` se abre la interfaz gráfica de escritorio. Para usar
el flujo anterior de consola, ejecuta `py .\\main.py --console`.

La aplicación permite elegir un libro Excel `.xlsx` o `.xlsm` y solicita un
período en formato `MM/AAAA`. En el archivo fuente actual, las fechas que tienen año 2030 se
interpretan como 2026 solo al solicitar un período de 2026 sin registros
directos. Si el año solicitado coincide con las fechas del libro, se procesan
sin ajuste. Otras equivalencias de año requieren confirmar el año de origen.
Los ajustes se aplican en memoria; el Excel original no se modifica.

El libro de entrada debe conservar las hojas `BIOMETRICO` y `HORARIOS AE`.
El lector busca los encabezados originales:

- `BIOMETRICO`: `3. Apellidos y nombres`, `4. Cedula`, `7. Fecha`,
  `8. Marc/Ent` y `9. Marc/Sal`. `9. Observaciones` y `10. Justificación`
  son opcionales. Los encabezados se detectan por nombre, aunque cambien de
  fila u orden, admitiendo alias normalizados para nombres, cédulas, fechas y
  marcaciones. Se admite que nombre y cédula estén repetidos en cada fila o
  aparezcan solo al inicio del bloque del docente, incluso en celdas combinadas.
  La identidad se recupera dentro del bloque y se reinicia al cambiar de docente
  o encontrar `TOTAL HORAS MES`; esa fila de total no se procesa como marcación.
- `HORARIOS AE`: `Docente`, `Dia`, `Hora de entrada` y `Hora de salida`;
  `Feriados` es opcional. La hoja `DOCENTES` es un catálogo y no crea turnos.

Los días esperados se obtienen de los días declarados para cada docente en
`HORARIOS AE`. Las marcaciones repetidas de una misma persona y fecha se
envían a revisión y no se usan para sumar tiempos. En días con horario
habitual, el reporte marca el tiempo posterior al horario como pendiente de
validación.
En `Marcaciones`, los días con timbres faltantes se separan de los casos para
revisión; no se cuentan como faltantes los docentes sin identidad confirmada.
La pestaña incluye `Cédula`, `Nombre`, `Días con timbres faltantes`, `Detalle de
timbres faltantes` y `Casos para revisión`. Las observaciones y justificaciones
del archivo biométrico se conservan en la columna de revisión.

El Excel de salida contiene pestañas separadas `Marcaciones`, `Atrasos`,
`Salidas anticipadas` y `Horas extra`, con filtros y acumulados de tiempo que
pueden superar 24 horas.

Cuando el archivo incluye `DEDICACION` con sus columnas interpretables, se añade
la pestaña `Cumplimiento de horas`. Calcula horas planificadas, justificadas,
por cumplir, trabajadas y faltantes. La duración trabajada usa el intervalo real
de marcaciones válidas elegibles, sin limitarlo al horario asignado. Se permite
compensar duración entre días laborables elegibles de la misma semana, nunca
entre semanas; el faltante mensual suma los faltantes semanales. Excedentes y
tiempos no elegibles se mantienen separados. `Novedades semanales` muestra solo
semanas con faltantes o validaciones pendientes. Las observaciones informativas
por sí solas no crean permisos. Los permisos ambiguos quedan pendientes.
El reporte mide duración semanal registrada; no mide puntualidad ni concede
autorización institucional de horas adicionales. Si el módulo nuevo falla o falta
`DEDICACION`, se informa el motivo y se conservan las cuatro pestañas anteriores;
el libro fuente no se modifica.

La pestaña de cumplimiento tiene nueve columnas: identificación, nombre,
dedicación semanal, horas justificadas, horas por cumplir, horas trabajadas,
horas faltantes, novedades semanales y observaciones.

La ventana también ofrece la modalidad independiente **Horas trabajadas
semanales**. Al cargar el Excel detecta todas sus pestañas y sugiere las hojas
para registros biométricos, docentes a evaluar y horas semanales por devengar.
Los nombres pueden ser personalizados: la detección usa alias normalizados y
encabezados; si hay más de una coincidencia o ninguna, elige manualmente en los
selectores. La misma hoja no se puede asignar a más de una función. El botón
**Formato semanal** muestra los encabezados requeridos y permite guardar una
plantilla de ejemplo.

La hoja de registros biométricos requiere `Fecha`, `Entrada` y `Salida`;
Identificación, nombre y `Horas` son opcionales si se reconocen. La lista de
docentes requiere Identificación y nombre. La hoja de devengar requiere nombre
docente y `Horas devengar`; la descripción es opcional. Se admiten las
equivalencias existentes, encabezados en distinto orden y encabezados que no
estén en la primera fila. Las pestañas originales `BIOMETRICO`, `DOCENTES` y
`DEVENGAR` siguen siendo compatibles.

La modalidad toma la lista de personas de la hoja de docentes seleccionada,
suma intervalos biométricos por semanas de lunes a domingo y genera
`horas_trabajadas_MM_AAAA.xlsx`. No aplica horarios, feriados ni topes
contractuales y no ejecuta los reportes del análisis completo.

Las pruebas sintéticas se ejecutan con `python -m unittest discover -s tests -v`.

En esta modalidad se pueden agregar fechas no laborables del período desde el
apartado **Días no laborables**; el listado es opcional y se puede quitar fecha
por fecha. La dedicación semanal de `devengar` se distribuye en partes iguales
entre lunes y viernes. El `Resumen de cumplimiento semanal` muestra solo las
semanas en que el tiempo registrado quedó por debajo de esa referencia. Es una
estimación proporcional porque el módulo no dispone de horarios individuales.

## Excepciones del período

Antes de generar el reporte, la consola pide dos listas opcionales. Separa
varios valores con comas o pulsa Enter para omitir el campo.

- Fechas excluidas, por ejemplo `25/03/2026`. Los feriados o suspensiones de
  día completo quedan fuera de los cuatro cálculos, incluso si hubo timbres.
- Salidas excepcionales, por ejemplo `13/03/2026 13:30`. La hora indicada
  reemplaza la salida programada solo si es anterior. Si el turno termina
  a la hora de corte o antes, se usa su salida programada. Cuando aplica
  el corte, salir antes suma salida anticipada, salir después suma horas
  extra directamente y salir justo a esa hora no genera novedad de salida.
  La hora de entrada no interviene en esta comparación.

Si una fecha está excluida y también tiene una salida excepcional, prevalece
la exclusión de todo el día.

## Ejecución en Windows

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
py .\\main.py
```

Para comparar con el flujo de consola:

```powershell
py .\\main.py --console
```
