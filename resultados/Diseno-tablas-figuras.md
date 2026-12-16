# Diseño de tablas y figuras del capítulo V

Propuesta para la revisión del profesor: se identifican 12 tablas descriptivas, 12 figuras y una tabla inferencial prevista. La numeración es provisional dentro del capítulo de resultados. Cada indicador de la matriz de la variable dependiente tiene una tabla y una figura asignadas.

Los gráficos muestran exclusivamente el pretest de la sede Central del 27/10/2026. El postest está pendiente y nunca se representa como cero. Los indicadores principales evalúan cada objetivo; los complementarios ayudan a interpretar tiempos, errores y control.

## Tablas previstas

| Tabla | Título |
| --- | --- |
| 5.1 | Tiempos de registro y atención de pedidos |
| 5.2 | Errores y atención correcta de pedidos |
| 5.3 | Tiempo de registro de movimientos de inventario |
| 5.4 | Exactitud, quiebres de stock y trazabilidad del inventario |
| 5.5 | Tiempos de consolidación y ciclo de producción |
| 5.6 | Cumplimiento de órdenes e integridad del registro de mermas |
| 5.7 | Consumo, desviación y mermas de insumos |
| 5.8 | Tiempos de cierre y elaboración de reportes de caja |
| 5.9 | Movimientos de caja incorrectos |
| 5.10 | Discrepancia absoluta del saldo de caja |
| 5.11 | Tiempos de procesamiento de planilla y emisión de boletas |
| 5.12 | Errores de cálculo y consistencia monetaria de liquidaciones |
| 5.13 | Comparación de los indicadores principales: diseño inferencial |

## Criterios del diseño

Se usarán barras horizontales desde cero, etiquetas de valores y unidades explícitas. Los porcentajes tendrán escala de 0 a 100 y su numerador/denominador. Los minutos, porcentajes, kilogramos y soles se presentan en ejes separados. Las figuras con dos paneles indican sus escalas independientes. No se usarán gráficos tridimensionales. Los tiempos por caso conservarán los códigos de operación; la estadística resumida estará en las tablas. Con n = 1 se mostrará el valor observado, sin desviación estándar ni intervalo inventado.

## Objetivo específico 1: determinar el impacto de ERP VS en la gestión de pedidos.

| Indicador | Unidad | Origen en Excel | Tabla | Figura | Cambio favorable |
| --- | --- | --- | --- | --- | --- |
| Tiempo de registro de pedidos | min | VD1_Pedidos: K→L; P | 5.1 | 5.1 | Menor |
| Tiempo de atención de pedidos (principal) | min | VD1_Pedidos: K→M; Q | 5.1 | 5.1 | Menor |
| Cantidad y porcentaje de pedidos con errores | pedidos; % | VD1_Pedidos: N | 5.2 | 5.2 | Menor |
| Pedidos atendidos correctamente | % (pedidos) | VD1_Pedidos: O | 5.2 | 5.2 | Mayor |

### Figura 5.1. Tiempos de registro y atención por pedido

La atención total incluye el registro: las dos barras no se suman. Cada categoría representa un pedido. Menor tiempo es la dirección favorable del indicador principal.

![Figura 5.1](figuras/figura-01.png)

### Figura 5.2. Errores y atención correcta de pedidos

Cada barra usa 10 pedidos como denominador. Menos errores y mayor atención correcta son favorables. Los dos campos se registran por separado en la ficha.

![Figura 5.2](figuras/figura-02.png)

## Objetivo específico 2: determinar el impacto de ERP VS en la gestión de inventarios.

| Indicador | Unidad | Origen en Excel | Tabla | Figura | Cambio favorable |
| --- | --- | --- | --- | --- | --- |
| Tiempo de registro de movimientos | min | VD2A_Movimientos: M→N; T | 5.3 | 5.3 | Menor |
| Exactitud del inventario (principal) | % (conteos) | VD2B_Conteos: L, M; N | 5.4 | 5.4 | Mayor |
| Cantidad y porcentaje de requerimientos con quiebre | requerimientos; % | VD2C_Requerimientos: M, N; O | 5.4 | 5.4 | Menor |
| Movimientos trazables | % (movimientos) | VD2A_Movimientos: S | 5.4 | 5.4 | Mayor |

### Figura 5.3. Tiempo de registro por movimiento de inventario

Tiempo desde el movimiento físico hasta su registro. Media: 15,25 minutos; cada barra es un movimiento.

![Figura 5.3](figuras/figura-03.png)

### Figura 5.4. Exactitud, quiebres de stock y trazabilidad del inventario

Los denominadores son distintos. Mayor exactitud y trazabilidad son favorables; menor frecuencia de quiebres es favorable. La trazabilidad corresponde a lo declarado en el archivo.

![Figura 5.4](figuras/figura-04.png)

## Objetivo específico 3: determinar el impacto de ERP VS en la gestión de producción.

| Indicador | Unidad | Origen en Excel | Tabla | Figura | Cambio favorable |
| --- | --- | --- | --- | --- | --- |
| Tiempo de consolidación (principal) | min | VD3A_Consolidaciones: K→L; M | 5.5 | 5.5 | Menor |
| Tiempo de ciclo por lote | min | VD3B_Lotes: K→L; O | 5.5 | 5.5 | Menor, con carga comparable |
| Órdenes de producción cumplidas | % (órdenes) | VD3C_Ordenes: K, M, N, O; P | 5.6 | 5.6 | Mayor |
| Desviación del consumo de insumos | kg; % | VD3D_Insumos: L, M; Q, R | 5.7 | 5.7 | Menor desviación |
| Cantidad y porcentaje de mermas | kg; % | VD3D_Insumos: M, N; S | 5.7 | 5.7 | Menor, con verificación |
| Eventos de merma con registro íntegro | % (eventos) | VD3D_Insumos: O, P; T | 5.6 | 5.6 | Mayor |

### Figura 5.5. Tiempos de consolidación y ciclo de producción

Los paneles tienen escalas independientes. La consolidación es el indicador principal (media: 29,00 min). Los lotes corresponden a productos y cantidades distintos; su duración no es un ranking de eficiencia.

![Figura 5.5](figuras/figura-05.png)

### Figura 5.6. Cumplimiento de órdenes e integridad del registro de mermas

Cumplir una orden exige cantidad y plazo. La integridad se calcula con los conteos de eventos consignados y requiere confirmar códigos únicos. Mayor porcentaje es favorable en ambos indicadores.

![Figura 5.6](figuras/figura-06.png)

### Figura 5.7. Consumo previsto, consumo real y merma por lote e insumo

Consumo previsto total: 21,85 kg; real: 22,80 kg. Desviación absoluta: 0,95 kg (4,35 % del previsto); merma: 0,85 kg (3,73 % del consumo real). La merma es parte del consumo real y no debe sumarse a él. Acercar el consumo al previsto requiere conservar la cantidad y calidad producidas.

![Figura 5.7](figuras/figura-07.png)

## Objetivo específico 4: determinar el impacto de ERP VS en la gestión de cajas.

| Indicador | Unidad | Origen en Excel | Tabla | Figura | Cambio favorable |
| --- | --- | --- | --- | --- | --- |
| Tiempo de cierre (principal) | min | VD4A_Cierres: L→M; P | 5.8 | 5.8 | Menor |
| Discrepancia absoluta del saldo | S/ | VD4A_Cierres: N, O; Q | 5.10 | 5.9 | Menor |
| Cantidad y porcentaje de movimientos incorrectos | movimientos; % | VD4B_Movimientos: M, N, O; Q | 5.9 | 5.10 | Menor |
| Tiempo de elaboración de reportes | min | VD4C_Reportes: K→L; M | 5.8 | 5.8 | Menor |

### Figura 5.8. Duración del cierre y de los reportes de caja

El cierre es el indicador principal; solo se observó uno. Los reportes son operaciones distintas. No se estiman intervalos ni dispersión del cierre con un único caso.

![Figura 5.8](figuras/figura-08.png)

### Figura 5.9. Discrepancia absoluta del saldo de caja

Saldo registrado: S/ 1850,50; saldo verificado: S/ 1845,50. La diferencia absoluta es S/ 5,00; no expresa por sí sola su causa. Menor discrepancia es favorable.

![Figura 5.9](figuras/figura-09.png)

### Figura 5.10. Movimientos de caja correctos e incorrectos

El indicador de la tesis es la cantidad y porcentaje de movimientos incorrectos. Se muestra su complemento para facilitar la lectura. Un error fue de importe y otro de medio de pago.

![Figura 5.10](figuras/figura-10.png)

## Objetivo específico 5: determinar el impacto de ERP VS en la gestión de planilla.

| Indicador | Unidad | Origen en Excel | Tabla | Figura | Cambio favorable |
| --- | --- | --- | --- | --- | --- |
| Tiempo de procesamiento (principal) | min | VD5A_Planilla: M→N; O | 5.11 | 5.11 | Menor, con carga comparable |
| Cantidad y porcentaje de liquidaciones con error | liquidaciones; % | VD5B_Liquidaciones: L:O; T, U | 5.12 | 5.12 | Menor |
| Tiempo de emisión de boletas | min | VD5B_Liquidaciones: R→S; W | 5.11 | 5.11 | Menor |
| Consistencia con asistencia y pagos | % (liquidaciones) | VD5B_Liquidaciones: O, P, Q; V y respaldo de asistencia | 5.12 | 5.12 | Mayor; cobertura parcial actual |

### Figura 5.11. Procesamiento de planilla y emisión de boletas

Los paneles tienen escalas independientes. La unidad del procesamiento es el periodo; la de emisión es la boleta. Ocho liquidaciones no son ocho periodos. Tiempo medio de emisión: 8,00 min.

![Figura 5.11](figuras/figura-11.png)

### Figura 5.12. Errores de cálculo y consistencia monetaria de liquidaciones

Menor porcentaje de errores y mayor consistencia son favorables. La segunda barra compara importes del Excel; la consistencia completa con asistencia y pagos exige revisión documental independiente.

![Figura 5.12](figuras/figura-12.png)

## Diseño del análisis inferencial

La tabla 5.13 se reserva para los cinco contrastes principales. Tendrá una fila por objetivo y las columnas: objetivo/indicador, unidad, n pretest, resultado pretest, n postest, resultado postest, cambio (postest menos pretest), intervalo de confianza, prueba aplicada, valor p y decisión. En indicadores porcentuales, el cambio se expresará en puntos porcentuales. En tiempos, se expresará en minutos. El umbral previsto en la metodología es 0,01 por contraste. Las celdas sin postest dirán «Pendiente». Los indicadores complementarios no generan automáticamente contrastes adicionales.