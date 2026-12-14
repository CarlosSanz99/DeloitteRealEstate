# Informe estructural en texto para pegar en el chat (sin adjuntar archivos)

Esta guía es para quien solo usa Excel y no puede adjuntar archivos al chat.
La macro **InformeEstructura** describe la estructura del libro en varios trozos de texto, llamados *bloques*. Cada bloque se copia y se pega en el chat.

**Qué incluye:** todas las hojas, también las ocultas, con un alias (Hoja 01, Hoja 02…). De cada hoja da:
- si es visible u oculta;
- el rango usado y sus dimensiones;
- los encabezados genéricos;
- el recuento de fórmulas y sus patrones generalizados.

**Qué no incluye:**
- valores, resultados ni filas de datos;
- nombres de personas o proveedores, direcciones, identificadores ni importes;
- rutas, enlaces externos ni nombres reales de hojas.

> El informe es una **descripción estructural inicial**. No es una auditoría: ni la estructura ni las fórmulas quedan verificadas por generarlo.

**Necesitas** Excel para Windows (2016, 2019, 2021 o Microsoft 365). En Mac no funciona.

---

## Paso 0. Prepara una copia del libro (2 min)

1. Descarga o copia el libro de presupuesto (la versión de 49 pestañas) en la carpeta **Descargas** de tu equipo.
2. Si lo tenías abierto en Excel, **ciérralo**.

## Paso 1. Pega la macro en un libro en blanco (3 min)

1. Guarda el archivo **InformeEstructuraTexto.bas** en tu equipo.
2. En Excel, abre un **libro en blanco** con `Ctrl + N`.
3. Pulsa `Alt + F11` para abrir el editor de VBA.
4. Pulsa **Archivo › Importar archivo…** y elige **InformeEstructuraTexto.bas**.
5. Cierra el editor de VBA.

<details>
<summary>Si "Importar archivo" no aparece o da error</summary>

1. En el editor de VBA, pulsa **Insertar › Módulo**.
2. Abre `InformeEstructuraTexto.bas` con el Bloc de notas.
3. Copia todo **a partir de la segunda línea** y pégalo en el módulo. La primera línea, `Attribute VB_Name = ...`, no se copia.
</details>

## Paso 2. Ejecuta la macro (1 a 5 min)

1. Pulsa `Alt + F8`, elige **InformeEstructura** y pulsa **Ejecutar**.
2. Elige la **copia** del Paso 0.
3. Espera. En la barra de abajo verás "Analizando Hoja 05 de 49…". Para cancelar, pulsa `Esc`.
4. Al terminar pasan tres cosas:
   - se abre la carpeta del informe;
   - se abre el primer bloque en el Bloc de notas;
   - aparece un mensaje con el número de bloques.

La carpeta está **solo en tu equipo**, en `%LOCALAPPDATA%\InformeEstructuraExcel\`, y no se sincroniza con OneDrive ni con SharePoint.

| Archivo | Qué hacer |
| --- | --- |
| `Bloque_01_de_NN.txt`, `Bloque_02_de_NN.txt`… | Copiarlos y pegarlos en el chat, en orden |
| `NO_PEGAR_correspondencia_alias.txt` | **No pegarlo.** Dice qué hoja real es cada alias. Es solo para ti |

## Paso 3. Revisa y pega cada bloque (1 min por bloque)

Para cada bloque, en orden:

1. Ábrelo con doble clic. Se abre en el Bloc de notas.
2. **Léelo por encima.** Si ves el nombre de una persona, de un proveedor o de un edificio, bórralo o cámbialo por algo genérico, como `Contraparte A`.
3. Pulsa `Ctrl + A` y luego `Ctrl + C`.
4. Pégalo en el chat del proyecto con `Ctrl + V` y envíalo.
5. Cada bloque empieza con `=== INFORME ESTRUCTURAL - BLOQUE 03 de 11 ===` y termina con `=== FIN DEL BLOQUE 03 de 11 ===`. Así veo si falta alguno.

Si el chat no acepta un bloque por ser demasiado largo, pégalo en dos mitades seguidas.

## Paso 4. Al terminar

- Cierra el libro en blanco del Paso 1 **sin guardar**.
- Si quieres, anota en tu equipo qué hoja real es cada alias, por ejemplo en `NO_PEGAR_correspondencia_alias.txt`. **No pegues esa correspondencia en el chat.**
- La carpeta del informe puedes borrarla cuando terminemos.

---

## Cómo protege la información

- Abre la copia **en solo lectura**: no actualiza vínculos, no recalcula y no ejecuta las macros del libro. Tampoco guarda la copia.
- **Hojas, tablas y nombres definidos** salen siempre con alias (`Hoja 01`, `Tabla01`, `Nombre01`), nunca con su nombre real.
- **Fórmulas** se generalizan así:
  - los textos pasan a `<txt>`;
  - los números pasan a `<n>`, salvo los genéricos (0 a 31, 100, 360, 365, 366 y 1000);
  - las referencias a otro libro pasan a `<externo>`, sin la ruta;
  - los identificadores largos pasan a `<id>`.
- **Encabezados y columnas de tablas** solo se muestran si todas sus palabras son genéricas, como *renta*, *fecha*, *inicio*, *m2* o *proveedor*. Si no, aparecen como `<generico>` o `<col>`.
  - Ejemplos: "Renta anual (EUR)" se mantiene; "Juan Pérez", "Torre Norte" o "NIF" se sustituyen.
- **Vínculos, conexiones y consultas** solo se cuentan. No se muestran sus nombres ni sus rutas.

Lo que sí aparece:
- las direcciones de celda (por ejemplo `D17`) y los rangos;
- los nombres de las funciones de Excel;
- los recuentos.

## Si algo falla

| Síntoma | Qué hacer |
| --- | --- |
| `Alt + F11` no abre nada, o las macros están bloqueadas | Tu equipo bloquea VBA por política. Avísame y lo hacemos con la plantilla manual |
| "Ya hay un libro abierto con ese mismo nombre" | Cierra la copia o el original y vuelve a ejecutar |
| "No se pudo completar el informe" | Copia el texto del mensaje (sale un número de error). Si aparece una ruta o el nombre de un archivo, bórralo. Luego pégalo en el chat |
| Tarda más de 15 minutos | Pulsa `Esc` y avísame |
