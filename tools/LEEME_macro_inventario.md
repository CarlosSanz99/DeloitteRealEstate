# Inventario del libro con una macro de Excel (sin Python)

Esta guía es para quien solo usa Excel. Hay que hacerlo **una vez** y tarda unos 10 minutos.

La macro **solo lee** la estructura del libro: qué hojas hay, cómo se conectan y qué fórmulas usan.
**No copia importes ni datos.** Crea un libro nuevo con el inventario y no modifica el original.

**Necesitas** Excel para Windows (2016, 2019, 2021 o Microsoft 365).
En Mac no funciona.

---

## Paso 0. Prepara una copia del libro (2 min)

1. Abre la carpeta de SharePoint o OneDrive donde está el libro de presupuesto (la versión de 49 pestañas).
2. Descárgalo en tu equipo, por ejemplo en `Descargas`. Si ya lo tienes sincronizado, cópialo a otra carpeta.
3. **Cierra ese libro en Excel** si lo tenías abierto.

> Trabajamos sobre una copia para no bloquear el original ni a tus compañeros.

## Paso 1. Pega la macro en un libro en blanco (3 min)

1. Descarga el archivo **InventarioLibro.bas** que te he pasado. Guárdalo, por ejemplo, en `Descargas`.
2. En Excel, abre un **libro en blanco** con `Ctrl + N`.
3. Pulsa `Alt + F11`. Se abre el editor de VBA, una ventana gris con menús.
4. En el menú, pulsa **Archivo › Importar archivo…** (en inglés: *File › Import File…*).
5. Elige **InventarioLibro.bas** y pulsa **Abrir**.
   A la izquierda aparecerá **Módulos › InventarioLibro**.
6. Cierra el editor de VBA (la X de arriba a la derecha) para volver a Excel.

<details>
<summary>Si "Importar archivo" no aparece o da error</summary>

1. En el editor de VBA, pulsa **Insertar › Módulo**.
2. Abre `InventarioLibro.bas` con el Bloc de notas: clic derecho › Abrir con › Bloc de notas.
3. Selecciona **todo a partir de la segunda línea**. La primera, `Attribute VB_Name = ...`, no se copia.
4. Copia el texto y pégalo en la ventana blanca del módulo.
</details>

## Paso 2. Ejecuta la macro (1 a 5 min)

1. En Excel, pulsa `Alt + F8`.
2. Elige **InventarioEstructura** y pulsa **Ejecutar**.
3. Se abre una ventana para elegir archivo. Selecciona la **copia** del Paso 0.
4. Excel pregunta *"¿Sustituir los nombres de las hojas por H01, H02…?"*.
   - Responde **Sí**, porque hay hojas con nombres de personas o de empresas.
   - Se abrirá además un libro aparte llamado **NO_COMPARTIR** con la equivalencia entre H01, H02… y los nombres reales. Guárdalo solo en tu equipo y **no lo compartas**.
5. Espera. En la barra de abajo verás "Analizando hoja X de 49…". Para cancelar, pulsa `Esc`.
6. Al terminar aparece "Inventario terminado en N segundos".

## Paso 3. Revisa y completa el inventario (unos 30 min, cuando puedas)

Se abre un **libro nuevo** con estas hojas:

| Hoja | Qué contiene |
| --- | --- |
| **LEEME** | Resumen: número de hojas, fórmulas y hallazgos, y qué incluye y qué no |
| **Hojas** | Una fila por pestaña con sus recuentos. **Las columnas amarillas las rellenas tú** |
| **Dependencias** | Qué hoja lee de cuál, y cuántas celdas |
| **Hallazgos** | Posibles problemas: referencias rotas, vínculos externos, valores pegados sobre fórmulas, fórmulas distintas en una misma columna… |
| **Patrones** | Las fórmulas más repetidas de cada hoja, escritas en formato R1C1 |
| **Objetos** | Nombres definidos, tablas, tablas dinámicas, vínculos y conexiones |
| **PowerQuery** | El código de las consultas, sin rutas ni textos |

En la hoja **Hojas**, rellena las columnas amarillas. Si no sabes algo, escribe "no sé" y no te lo inventes:

- **proposito**: para qué sirve la pestaña, en una frase.
- **tipo**: input, cálculo, control, output, reporte, soporte, histórico u obsoleta.
- **usuarios**: el rol, no el nombre. Por ejemplo: "analista CRE" o "controller".
- **frecuencia_uso**: diaria, semanal, mensual, anual o nunca.
- **fuente_datos**: de dónde vienen los datos.
- **actualizacion**: manual, consulta, vínculo o pegado.
- **periodo_y_unidades**: por ejemplo "mensual, EUR sin IVA, m² construidos".
- **problemas_conocidos**, **prioridad** y **dudas**.

**Antes de compartir**, echa un vistazo rápido. Busca nombres de personas o de empresas en los nombres de tablas, columnas, nombres definidos, conexiones y consultas. Si alguno aparece, cámbialo por algo genérico, como "Contraparte A".

## Paso 4. Guarda y comparte

1. Guarda el libro nuevo como **Inventario_estructura.xlsx**. Usa *Libro de Excel*, no el formato con macros.
2. Súbelo a este chat.
3. Cierra el libro en blanco del Paso 1 **sin guardar**. La macro no hace falta guardarla.

---

## Si algo falla

| Síntoma | Qué hacer |
| --- | --- |
| `Alt + F11` no abre nada, o sale "las macros están deshabilitadas" | Tu equipo bloquea VBA por política. Avísame y lo hacemos con la plantilla manual |
| "Ya hay un libro abierto con el nombre…" | Cierra la copia o el original y vuelve a ejecutar |
| Pide una contraseña | El libro está protegido. Usa una copia sin contraseña o avísame |
| Mensaje "No se pudo completar el inventario" | Haz una captura del mensaje (sale el número de error) y compártela |
| Tarda más de 15 minutos | Pulsa `Esc` y avísame. Habrá alguna hoja con un rango enorme |

## Qué hace y qué no hace la macro (para tu tranquilidad)

- Abre la copia **en solo lectura**. No actualiza vínculos, no recalcula y **no ejecuta macros** del libro analizado.
- **No guarda ni modifica** la copia.
- **No copia valores** de celdas. Los textos dentro de fórmulas y consultas se sustituyen por `<txt>`. Las rutas y las URL se reducen al nombre del archivo.
- **Sí incluye** lo siguiente, y por eso conviene revisarlo:
  - los nombres de tablas, columnas, nombres definidos, conexiones y pasos de consultas;
  - los números escritos dentro de las fórmulas, por ejemplo un `1.21` o un `12`.
