# Excel_Resaltador_FilaColumna
# Excel Resaltador de Fila y Columna

Complemento (.xlam) para Microsoft Excel que resalta dinámicamente la **fila y columna activa** mediante bordes exteriores. Diseñado para mejorar la visibilidad de la celda seleccionada sin alterar el contenido ni la estructura del libro.

Este resaltador funciona en **cualquier archivo**, en **todas las hojas**, y se activa/desactiva con un botón o macro global.

---

## Características principales

- Resaltado dinámico de la fila y columna activa.
- Bordes exteriores visibles y no intrusivos.
- Restauración automática de los bordes previos.
- Límite configurable de filas y columnas para evitar ralentizaciones.
- No modifica contenido ni estilos internos de las celdas.
- Funciona en cualquier libro abierto.
- Compatible con Excel 2010 o superior.

---

##  Instalación

1. Descarga el archivo `.xlam` desde este repositorio.
2. Abre Excel → **Archivo → Opciones → Centro de confianza → Configuración del Centro de confianza → Configuración de macros**.
3. Habilita:
   - ✔ "Habilitar macros"
   - ✔ "Confiar en el acceso al modelo de objetos de proyectos VBA"
4. Ve a **Archivo → Opciones → Complementos**.
5. En la parte inferior, selecciona **Complementos de Excel** y pulsa **Ir…**
6. Haz clic en **Examinar…** y selecciona `Excel_Resaltador_FilaColumna.xlam`.
7. (Opcional) Agrega el botón de activación a la **Barra de acceso rápido** o a la **Cinta de opciones**.

---

##  Funcionamiento interno

El complemento utiliza:

- Una clase con eventos (`Application.SheetSelectionChange`)
- Un sistema de respaldo de bordes (solo 4 por movimiento)
- Límites de rango para evitar tocar millones de celdas
- Restauración automática al cambiar de selección o desactivar el resaltado

### Flujo interno:

1. Detecta la celda seleccionada.
2. Restaura los bordes previos.
3. Guarda los bordes actuales (si existen).
4. Aplica bordes rojos a la fila y columna activa.
5. Mantiene el proceso estable sin afectar el rendimiento.

---

##  Bug conocido (documentado oficialmente)

> **Bug:**  
> Si Excel no puede determinar con exactitud si existía un borde previo (por ejemplo, bordes recién creados y no consolidados), el resaltador **asume que sí existía** y dibuja un borde por defecto al restaurar.

### Motivo técnico

Excel devuelve valores inconsistentes para bordes no consolidados:

- `LineStyle = 0`
- `Color = 0`
- `Weight = 0`

Esto hace imposible distinguir entre:

- “No había borde”
- “Había borde, pero Excel no lo sabe”

### Solución implementada

El resaltador aplica un **borde mínimo válido** cuando Excel no puede determinar el estado real del borde.

### Estado

✔ Comportamiento esperado  
✔ Documentado  
✔ No afecta la estabilidad del complemento

---

## Limitaciones

- Excel no expone información confiable de bordes no consolidados.
- No restaura bordes generados por formato condicional.
- No se recomienda usar límites extremadamente altos (más de 50 000 filas).
- Excel puede comportarse de forma inconsistente en hojas sin cuadrícula o con bordes parciales.

---

## Configuración avanzada

Puedes modificar en el código:

- Color del borde  
- Grosor del borde  
- Límites de filas/columnas  
- Modo “solo fila”  
- Modo “solo columna”  

---

##  Autor

**Floppy**  
Creador del complemento y del sistema de restauración de bordes.
Dudas o bugs reportar en telegram a @Abraham0611
---

##  Licencia

MIT License.  
Puedes usar, modificar y distribuir libremente este proyecto.

