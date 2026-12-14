# Herramientas

> **¿Solo usas Excel y solo puedes pegar texto en el chat?** Usa la macro `InformeEstructuraTexto.bas`. Los pasos están en [LEEME_informe_texto.md](LEEME_informe_texto.md).
> Genera un informe estructural en bloques de texto para copiar y pegar. Todo sale con alias y generalizado.
>
> **¿Puedes compartir un archivo?** La macro `InventarioLibro.bas` crea el inventario en un libro de Excel. Los pasos están en [LEEME_macro_inventario.md](LEEME_macro_inventario.md).

## `inventario_libro.py` — inventario estructural seguro de un libro Excel

Lee un `.xlsx` o `.xlsm` **solo en modo lectura** y genera el mapa de su estructura
(hojas, visibilidad, fórmulas, dependencias, hallazgos) **sin exportar valores de celdas**.

### Uso

```bash
pip install openpyxl            # única dependencia
python tools/inventario_libro.py "COPIA del libro.xlsx" salida_inventario --alias-hojas
```

- Trabaja siempre sobre una **copia** del libro. El script no lo modifica, pero así no hay riesgo de bloquear el original en SharePoint.
- `--alias-hojas`: cambia los nombres de hoja por `H01`, `H02`… La tabla de equivalencias se guarda **fuera** de la carpeta de salida, en `salida_inventario_NO_COMPARTIR_alias_hojas.csv`.
- `--ocultar-numeros`: cambia los números escritos dentro de fórmulas por `<num>`. Úsalo si alguna fórmula lleva importes reales escritos.
- Un libro de unas 300.000 fórmulas tarda alrededor de 20 segundos.

### Qué genera (CSV con `;` y UTF-8, para abrir en Excel en español)

| Archivo | Contenido |
| --- | --- |
| `resumen.md` | Resumen: hojas, fórmulas, hallazgos por tipo, hojas sin dependencias |
| `hojas.csv` | Una fila por hoja con métricas **y columnas en blanco para completar** (propósito, tipo, usuarios, frecuencia, fuente, actualización, periodo y unidades, problemas, prioridad, dudas) |
| `dependencias.csv` / `dependencias.mmd` | Qué hoja lee de cuál y cuántas celdas (incluye tablas, nombres definidos, tablas dinámicas y libros externos) |
| `hallazgos.csv` | Registro de hallazgos con severidad, certeza y columnas para la revisión |
| `patrones.csv` | Fórmulas normalizadas a R1C1 más frecuentes por hoja |
| `nombres_definidos.csv`, `tablas.csv`, `tablas_dinamicas.csv`, `conexiones.csv` | Objetos del libro |
| `power_query.m.txt` | Código M de las consultas, con las URL reducidas al nombre del archivo |

### Qué detecta

- Hojas visibles, ocultas y muy ocultas; rango usado declarado frente al real.
- Errores (`#REF!`, `#N/A`, `#DIV/0!`…) según el último cálculo guardado.
- Fórmulas distintas a la dominante en una fila o columna (comparando su forma R1C1).
- Constantes numéricas pegadas en medio de una columna de fórmulas.
- Números escritos dentro de fórmulas (p. ej. `*1.03`), `IFERROR`, funciones volátiles (`INDIRECT`, `OFFSET`, `TODAY`…), referencias a columnas completas, `#REF!` y vínculos a otros libros.

### Qué NO sale del libro

Valores de celdas, textos entre comillas dentro de fórmulas (se sustituyen por `<txt>`) y rutas o URL completas.
**Sí salen** los nombres de hoja (salvo con `--alias-hojas`), de tablas, de columnas de tablas y de nombres definidos,
y los números escritos dentro de fórmulas (salvo con `--ocultar-numeros`). Revisa la carpeta antes de compartirla.

### Limitaciones

- Los errores salen del último cálculo guardado: si el libro se guardó sin recalcular, pueden no estar al día.
- Las fórmulas dentro de gráficos, formatos condicionales y macros VBA no se analizan (solo se cuentan).
- Una fórmula «distinta» no es necesariamente un error: subtotales y cabeceras cambian de forma a propósito.
- No admite `.xlsb` ni `.xls`: guarda una copia como `.xlsx`.

### Pruebas

```bash
python -m pytest tests/
```

Usan un libro 100 % sintético generado en la propia prueba.
