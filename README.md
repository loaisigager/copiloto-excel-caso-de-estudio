# Copiloto de Excel con modelos abiertos: caso de estudio

[English version](README.en.md)

Un chat junto a Excel que limpia, analiza y audita hojas de cálculo sin depender de un add-in de pago: **el modelo de IA escribe código pandas, la app lo valida y lo ensaya en memoria, una persona ve qué va a cambiar y decide, y cada cambio aplicado queda registrado con su valor original.**

> **El código todavía no está publicado.** Este repositorio documenta cómo está hecho, con videos y capturas del programa funcionando en Excel. Si quieres ver el código o un recorrido en vivo, escríbeme.

![El copiloto limpia una hoja de ventas: vista previa, código y Aplicar](media/copiloto_demo.gif)

## Videos

https://github.com/user-attachments/assets/791b8054-8808-4a65-b479-2b11f934cec2

| Video | Español | English |
|---|---|---|
| Demo: limpieza, dashboard y lienzo interactivo (1 min 15 s) | [ver](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/demo_es.mp4) | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/demo_en.mp4) |
| De una hoja sucia a la revisión del mes: de dónde sale cada valor (1 min 45 s) | [ver](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/auditoria_es.mp4) | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/auditoria_en.mp4) |
| De «no certificado» a «certificado»: tres meses de ventas en cuatro pedidos (1 min 18 s) | [ver](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/certificado_es.mp4) | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/certificado_en.mp4) |
| Dos archivos, un mismo examen: uno no se certifica y el otro sí (2 min 54 s) | [ver](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/dos_casos_es.mp4) | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/dos_casos_en.mp4) |
| Sin atarse a ninguna tabla: qué lee Python antes de llamar al modelo, con cuatro libros distintos (5 min 27 s) | solo en inglés | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/cualquier_tabla_en.mp4) |

Son **datos de prueba**: los montos están alterados y los errores (repetidos, vacíos, «N/D», espacios de más) se pusieron a propósito, así se sabe de antemano cuántos hay. Las esperas están aceleradas y marcadas con ×N. El tercer video muestra 18 controles porque se grabó antes de agregar el número 19, el de los valores que dejan de aparecer. El quinto usa otros cuatro libros, con datos sintéticos.

## El problema

Los asistentes de IA para Excel suelen tener dos límites:

- **Atan a una suscripción y a un proveedor.** Quise uno que funcionara con modelos abiertos o de bajo costo, y que cambiar de modelo fuera cambiar un par de líneas de configuración.
- **Cuesta saber qué hicieron.** Si una IA rellena miles de celdas, hay que poder contestar de dónde salió cada valor.

## En cifras

| | |
|---|---|
| Código | ≈7.100 líneas de Python en 5 módulos |
| Pruebas automáticas | 161, sin Excel, sin Windows y sin llamar al modelo |
| Controles de calidad | 19, con reglas fijas y sin IA |
| Tabla de prueba | 24.352 filas × 12 columnas |
| Lo que ve el modelo al escribir el código | Un resumen de las columnas y 5 filas de muestra |

**Stack:** Python · pandas · xlwings (COM) · Flask + pywebview · VBA · API compatible con OpenAI · pytest · Ruff.

## Cómo funciona

El modelo no toca Excel. Funciona como un chat de SQL, pero con pandas:

```mermaid
flowchart LR
    A["Pedido en el chat"] --> B["Contexto<br/>columnas, tipos, vacíos,<br/>relaciones y 5 filas"]
    B --> C["Modelo de IA<br/>escribe código pandas"]
    C --> D["Validador<br/>AST, lista de lo prohibido"]
    D --> E["Ensayo en memoria<br/>con todas las filas"]
    E -->|solo consulta| F["Respuesta<br/>en el chat"]
    E -->|cambia la hoja| G{"Vista previa<br/>la persona decide"}
    G -->|Aplicar| H["Escritura en Excel<br/>agrupada"]
    G -->|Descartar| I["La hoja<br/>queda igual"]
    H --> J["Registro<br/>DecisionLog"]
    I --> J
```

1. **Contexto.** La app lee la tabla que rodea la celda activa y describe sus columnas. También busca relaciones que se cumplen en los datos, como `total = cantidad × precio`, y qué datos están copiados en varias filas, como el flete de un pedido repetido en cada una de sus líneas: sumarlo fila por fila lo contaría varias veces. Lo deduce de los datos, sin una lista de columnas escrita a mano.
2. **Código.** El modelo contesta con pandas y con herramientas de hoja: colores, fórmulas, gráficos, tablas dinámicas, dashboard.
3. **Ensayo.** El código corre sobre una copia en memoria. La app compara el antes y el después, y sabe exactamente qué celdas y filas cambiarían.
4. **Decisión.** Las consultas se contestan al momento. Los cambios en la hoja esperan a que alguien pulse **Aplicar** o **Descartar**, con el código a la vista.
5. **Escritura.** Antes de escribir se comprueba que la hoja siga igual que en la vista previa.

### Un ejemplo: 240 cantidades que decían «N/D»

El pedido fue «corrige los N/D de cantidad», sin explicar cómo. La app ya había detectado que total = cantidad × precio, así que el modelo hizo la cuenta al revés: 29,65 ÷ 5,23 = 5,67. Comparadas con el archivo original, **coinciden las 240**.

## Auditoría: quién aprueba no es la IA

El modelo ayuda a limpiar, pero el examen final son 19 controles escritos en Python: vacíos, duplicados, tipos mezclados, meses sin datos, totales que no cuadran, valores que se contradicen, productos que dejan de aparecer, entre otros.

El mismo examen, aplicado a dos archivos:

| | Archivo completo | Cuatro meses del mismo archivo |
|---|---|---|
| Líneas | 24.352 | 6.214 |
| Antes de limpiar | 10 de 19 controles por revisar | 5 de 19 por revisar |
| Filas repetidas borradas | 480 | 116 |
| Cantidades recuperadas | 240 | 60 |
| Unidades completadas | 5.200 | 1.307 |
| Tipos de pago completados | 2.592 | 677 |
| Después de limpiar | **NO CERTIFICADO**: 6 por revisar | **CERTIFICADO**: 19 de 19 |

El archivo completo no pasa, y es lo correcto: tiene meses sin datos y 308 pagos que nadie puede deducir. Para que el segundo pasara dejé fuera 59 ventas cuyo tipo de pago no se puede recuperar.

- **Las excepciones las explica una persona.** Al pedirle que acepte los meses sin datos, el copiloto no inventa la razón: pide un motivo escrito.
- **`DecisionLog`** guarda cada cambio aplicado o descartado: fecha, pedido, regla y código.
- **`DecisionLogCells`** guarda el valor original y el nuevo de cada celda. Las filas borradas se conservan completas.
- **Las cifras de los informes se verifican.** Cada número que redacta el modelo se busca entre los que calculó Python; los que no aparecen se listan al final.

«Certificado» significa que no se encontraron esos 19 problemas, no que cada dato sea verdadero.

## Decisiones técnicas

1. **Código en lugar de un menú de acciones.** La primera versión elegía entre acciones fijas (limpiar, rellenar, quitar duplicados) y solo servía para lo previsto. Ahora el modelo escribe la lógica de cada pedido, y agregar una capacidad es darle una herramienta más.
2. **Dos barreras para el código generado.** Un validador rechaza `import`, acceso a archivos, `eval` y otros caminos conocidos, y nada cambia en la hoja sin confirmación. No es una jaula perfecta, porque el código corre en el mismo proceso; por eso la vista previa es la protección principal.
3. **Escritura agrupada.** Escribir celda por celda por COM cuesta unos 100 ms por llamada: rellenar 2.900 celdas dispersas tardaba más de 5 minutos. Agrupar las celdas con el mismo valor lo bajó a segundos.
4. **Un Excel simulado para las pruebas.** Imita las hojas, los rangos y las llamadas COM que usa el motor, incluidos algunos de sus errores. Así las 161 pruebas corren en Linux en segundos.
5. **Un solo conteo de duplicados.** Dos informes daban números distintos porque uno ignoraba los espacios de más y el otro no. Ahora todos usan la misma función.

## Rendimiento medido

Con la tabla de 24.352 filas, Excel en una máquina virtual de Windows y DeepSeek V4.1 Flash:

| Paso | Tiempo |
|---|---|
| Leer la tabla y preparar el contexto | ≈2,3 s |
| Respuesta del modelo | ≈4–5 s |
| Aplicar colores a ≈4.300 celdas | ≈3 s |
| Corregir «N/D» y rellenar vacíos en dos columnas | ≈8 s |

Todo corre en un equipo con un Core i3 de 3.ª generación y 16 GB de RAM, con Linux Mint. Solo el modelo está en la nube.

## Límites

- Con un modelo en la nube, salen del equipo el resumen de las columnas, las filas de muestra y los últimos mensajes del chat. El informe escrito envía además los totales que calcula Python o, si la hoja no es una tabla, hasta 300 filas. También acepta un servidor local (Ollama, LM Studio), pero todavía no tengo mediciones con uno.
- Trabaja con una tabla a la vez: no cruza datos entre hojas.
- El registro permite saber qué cambió, pero no deshace los cambios ni guarda los colores anteriores.
- La calidad del código depende del modelo. Las mediciones y los videos son con DeepSeek V4.1 Flash.

## Capturas

| | |
|---|---|
| ![Vista previa](media/capturas/vista_previa.png) Vista previa antes de aplicar | ![Dashboard](media/capturas/dashboard.png) Dashboard con gráficos nativos de Excel |
| ![Lienzo](media/capturas/lienzo.png) Lienzo interactivo con filtros | ![Reporte de calidad](media/capturas/calidad.png) Reporte de calidad de datos |
| ![No certificado](media/capturas/no_certificado.png) El archivo completo no se certifica | ![Certificado](media/capturas/certificado.png) El de cuatro meses sí |
| ![DecisionLog](media/capturas/decision_log.png) `DecisionLog`: cada decisión y su regla | ![DecisionLogCells](media/capturas/decision_log_cells.png) `DecisionLogCells`: valor original y nuevo |

## Lo que aprendí

- **Un buen contexto ayuda mucho a un modelo barato.** Decirle que total = cantidad × precio, porque ya se comprobó en los datos, le permite corregir en lugar de adivinar.
- **Decir «no certificado» también es un buen resultado.** Limpiar arregla el formato; no devuelve los datos que nunca llegaron.
- **Un cero puede contar dos historias.** Un producto sin ventas en un mes puede ser una caída real o datos que faltan. El control lo señala y una persona decide.
- **Publicar mejora el producto.** La parte de auditoría nació del diagrama «Zero Black Box» de Othmane Afif. Guardar los valores originales y avisar de los productos que caen a cero salieron de sus comentarios en LinkedIn.

---

**German Ernesto Loáisiga Medina** · Desarrollo web, bases de datos, IA y automatización · Managua, Nicaragua · [github.com/loaisigager](https://github.com/loaisigager)
