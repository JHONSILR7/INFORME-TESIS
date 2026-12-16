"""Recalcula descriptivos del pretest sin modificar el Excel de origen.

Uso: python analizar_pretest.py /ruta/al/pretest.xlsx
Genera un borrador Markdown, un capítulo LaTeX y un PDF compilable aparte.
"""
import hashlib
import json
from pathlib import Path
import statistics as st
import sys

import openpyxl
from graficos_pretest import generate, design_document


def main():
    source = Path(sys.argv[1]).resolve()
    out = Path(__file__).resolve().parent
    cached = openpyxl.load_workbook(source, data_only=True)
    sheets = {}
    for sheet in cached:
        if sheet.title.startswith('VD'):
            sheets[sheet.title] = [
                dict(zip([c.column_letter for c in row], [c.value for c in row]))
                for row in sheet.iter_rows(min_row=5) if row[0].value == 'Pretest'
            ]
    assert all(r['B'] == 'Central' and str(r['D'])[:10] == '2026-10-27'
               and r['F'] in ('Terminado', 'Entregado') for rows in sheets.values() for r in rows)

    def rows(name):
        return sheets[name]

    def fmt(x):
        return f'{x:.2f}'.replace('.', ',')

    checks = []
    times = {}

    def durations(name, start, end, result):
        values = []
        for r in rows(name):
            assert r[start] is not None and r[end] is not None
            value = (r[end] - r[start]).total_seconds() / 60
            assert value >= 0
            assert r[result] is not None and abs(value - r[result]) < 0.000001
            checks.append(f'{name}: duración {result} recalculada')
            values.append(value)
        times[name + result] = values
        return values

    def numeric_row(label, values):
        sd = fmt(st.stdev(values)) if len(values) > 1 else 'No estimable'
        return [label, str(len(values)), fmt(st.mean(values)), fmt(st.median(values)),
                sd, f'{fmt(min(values))}–{fmt(max(values))}']

    def proportion(label, name, column, predicate):
        values = []
        for r in rows(name):
            expected = 'Sí' if predicate(r) else 'No'
            assert r[column] == expected, (name, column, r)
            checks.append(f'{name}: clasificación {column} recalculada')
            values.append(expected)
        n = len(values)
        k = values.count('Sí')
        return [label, f'{k}/{n}', fmt(100*k/n) + ' %']

    sections = []
    def section(title, text, tables, interpretation):
        sections.append((title, text, tables, interpretation))

    numeric_headers = ['Indicador (minutos)', 'n', 'Media', 'Mediana', 'DE muestral', 'Mín.–máx.']
    prop_headers = ['Indicador', 'Casos/total', 'Porcentaje']
    section('Gestión de pedidos: objetivo específico 1',
            'Se describieron 10 pedidos a mesa. El tiempo de atención se midió desde la solicitud hasta la entrega; incluye el tiempo de registro.',
            [(numeric_headers, [numeric_row('Registro', durations('VD1_Pedidos','K','L','P')),
                                numeric_row('Atención (principal)', durations('VD1_Pedidos','K','M','Q'))]),
             (prop_headers, [['Pedidos con errores', '2/10', '20,00 %'],
                             ['Pedidos atendidos correctamente', '8/10', '80,00 %']])],
            'La atención tomó en promedio 25,70 minutos. Dos pedidos se registraron con errores y ocho como atendidos correctamente. Estas frecuencias describen los casos observados y no establecen todavía un cambio por ERP VS.')
    # Las dos clasificaciones de pedidos son campos de observación, no fórmulas.
    assert sum(r['N']=='Sí' for r in rows('VD1_Pedidos')) == 2
    assert sum(r['O']=='Sí' for r in rows('VD1_Pedidos')) == 8

    inv_props = [proportion('Exactitud del inventario (principal)', 'VD2B_Conteos', 'N', lambda r:r['L']==r['M']),
                 proportion('Requerimientos con quiebre de stock', 'VD2C_Requerimientos', 'O', lambda r:r['N']<r['M'])]
    assert all(r['S']=='Sí' for r in rows('VD2A_Movimientos'))
    inv_props.append(['Movimientos declarados trazables', '8/8', '100,00 %'])
    section('Gestión de inventarios: objetivo específico 2',
            'Se revisaron 8 movimientos, 10 conteos de ítems y 6 requerimientos. Cada bloque tiene su propio denominador.',
            [(numeric_headers,[numeric_row('Registro de movimientos',durations('VD2A_Movimientos','M','N','T'))]),
             (prop_headers,inv_props)],
            'Siete de los diez conteos coincidieron con la cantidad registrada. Las discrepancias se encontraron en harina, café y chocolate. Dos requerimientos presentaron disponibilidad inferior a la cantidad necesaria. La trazabilidad está declarada en el archivo; requiere contrastar los respaldos citados.')

    ins = rows('VD3D_Insumos')
    assert all(r['K']=='kg' for r in ins)
    planned = sum(r['L'] for r in ins)
    actual = sum(r['M'] for r in ins)
    deviation = sum(abs(r['M']-r['L']) for r in ins)
    waste = sum(r['N'] for r in ins)
    events = sum(r['O'] for r in ins)
    complete = sum(r['P'] for r in ins)
    for r in ins:
        assert abs(r['Q']-abs(r['M']-r['L']))<1e-9
        assert abs(r['R']-abs(r['M']-r['L'])/r['L'])<1e-9
        assert abs(r['S']-r['N']/r['M'])<1e-9
    section('Gestión de producción: objetivo específico 3',
            'Se registraron 3 consolidaciones, 5 lotes, 5 órdenes y 10 registros de consumo asociados a esos lotes. Los bloques relacionados no se cuentan como muestras independientes adicionales.',
            [(numeric_headers,[numeric_row('Consolidación (principal)',durations('VD3A_Consolidaciones','K','L','M')),
                               numeric_row('Ciclo por lote',durations('VD3B_Lotes','K','L','O'))]),
             (prop_headers,[proportion('Órdenes cumplidas', 'VD3C_Ordenes','P',lambda r:r['N']>=r['K'] and r['O']<=r['M']),
                            ['Eventos de merma con registro íntegro',f'{complete}/{events}',fmt(100*complete/events)+' %']]),
             (['Indicador de insumos', 'Resultado'],[
                 ['Consumo previsto / real',f'{fmt(planned)} kg / {fmt(actual)} kg'],
                 ['Suma de desviaciones absolutas',fmt(deviation)+' kg'],
                 ['Desviación relativa al total previsto',fmt(100*deviation/planned)+' %'],
                 ['Merma registrada',fmt(waste)+' kg'],
                 ['Merma / consumo real total',fmt(100*waste/actual)+' %']])],
            'La consolidación tomó en promedio 29,00 minutos. Tres órdenes cumplieron cantidad y plazo; una quedó incompleta y otra terminó fuera del plazo. El promedio del ciclo reúne productos y tamaños de lote distintos, por lo que su comparación posterior deberá considerar esa composición. Las razones de consumo y merma se calcularon con totales en kilogramos, sin sumar porcentajes por fila. La integridad de eventos usa los conteos consignados; faltan códigos únicos por evento que permitan descartar duplicaciones entre insumos.')

    section('Gestión de cajas: objetivo específico 4',
            'Se registraron 1 cierre, 10 movimientos y 2 reportes. El saldo del cierre figura agrupado bajo el medio «Todos».',
            [(numeric_headers,[numeric_row('Cierre (principal)',durations('VD4A_Cierres','L','M','P')),
                               numeric_row('Elaboración de reportes',durations('VD4C_Reportes','K','L','M'))]),
             (prop_headers,[proportion('Movimientos incorrectos','VD4B_Movimientos','Q',lambda r:r['M']!=r['N'] or r['O']=='Sí')]),
             (['Indicador', 'Resultado'],[['Discrepancia absoluta del cierre','S/ 5,00']])],
            'El único cierre duró 35,00 minutos y presentó una diferencia absoluta de S/ 5,00 entre el saldo registrado y el verificado. Dos movimientos fueron clasificados como incorrectos: uno por importe y otro por medio de pago. Un solo cierre no permite estimar su variabilidad. El archivo no desagrega el arqueo por medio de pago.')
    assert abs(rows('VD4A_Cierres')[0]['N']-rows('VD4A_Cierres')[0]['O'])==5

    section('Gestión de planilla: objetivo específico 5',
            'Se registró el procesamiento de una planilla de septiembre de 2026, observado el 27 de octubre, y ocho liquidaciones de ese periodo.',
            [(numeric_headers,[numeric_row('Procesamiento (principal)',durations('VD5A_Planilla','M','N','O')),
                               numeric_row('Emisión de boletas',durations('VD5B_Liquidaciones','R','S','W'))]),
             (prop_headers,[proportion('Liquidaciones con error de cálculo','VD5B_Liquidaciones','U',lambda r:abs(r['O']-(r['L']-r['M']-r['N']))>0.005),
                            proportion('Consistencia monetaria según Excel','VD5B_Liquidaciones','V',lambda r:abs(r['O']-r['P'])<0.005 and abs(r['O']-r['Q'])<0.005)])],
            'El procesamiento del único periodo tomó 220,00 minutos (3 horas y 40 minutos). Tres liquidaciones presentaron error de cálculo y cuatro cumplieron la consistencia monetaria definida en el Excel. Esta última compara neto emitido, neto recalculado y pago; para sostener el indicador completo de consistencia con asistencia y pagos es necesario revisar también la asistencia. Las ocho liquidaciones no equivalen a ocho periodos de procesamiento independientes.')

    intro = ('Este borrador presenta la línea de base de la gestión operativa de Fusión San Roque, organizada conforme a los cinco objetivos específicos. '
             'El archivo suministrado contiene registros identificados como pretest de la sede Central, con fecha de observación 27 de octubre de 2026. '
             'No contiene registros del postest. Se describen los datos consignados, sin atribuir mejoras a la plataforma ERP VS ni generalizar a otras sedes o fechas. '
             'Los códigos de respaldo presentes en el Excel no sustituyen la revisión de los documentos originales. La cobertura definitiva del pretest y la selección de casos están pendientes de confirmar.')
    inference = [
        'El análisis inferencial responderá a las hipótesis específicas mediante la comparación pretest–postest de los cinco indicadores principales: tiempo de atención de pedidos, exactitud del inventario, tiempo de consolidación de producción, tiempo de cierre de caja y tiempo de procesamiento de planilla. Con el archivo actual no se calculan diferencias entre etapas, valores p ni decisiones de rechazo de hipótesis.',
        'Conforme al plan metodológico vigente, los tiempos se analizarán con t de Welch si los casos son independientes, o con t para pares si se observa la misma unidad en ambos momentos y se cumplen las condiciones del método. Para exactitud se prevé Pearson o Fisher con casos independientes, o McNemar con los mismos ítems y sedes emparejados. La selección definitiva deberá considerar la dependencia por sede, turno y periodo; tener dos etapas no basta para que los datos sean pareados.',
        'El plan vigente reserva un nivel global de 0,05 para cinco contrastes principales, con un umbral de 0,01 por contraste mediante Bonferroni. Se informarán cambio, dirección e intervalo de confianza cuando sea estimable. No se fabricará una puntuación global sumando minutos, porcentajes y dinero. La hipótesis general se interpretará según la regla ya establecida en la metodología: evidencia de cambio en al menos un indicador principal no implica mejora en todas las dimensiones.',
        'Además de obtener el postest, se deberá revisar la suficiencia de casos y la comparabilidad de las mediciones. Solo hay un cierre y un periodo de planilla en el pretest: esos datos no permiten estimar una desviación estándar de sus tiempos ni sostener por sí solos los contrastes previstos. Si no se consigue información suficiente, esas comparaciones se mantendrán descriptivas. El diseño de una sola empresa sin grupo de control limita la atribución causal incluso cuando se observe un cambio.',
    ]
    quality = [
        'Numeración: el documento principal actual tiene Metodología en el capítulo V. Este borrador usa provisionalmente V para Resultados por la indicación del usuario y permanece separado; la estructura final deberá resolverse antes de integrarlo.',
        'La hoja RESUMEN del Excel tiene rangos fijos que terminan en las filas actuales. Agregar el postest fuera de esos rangos dejaría registros sin incluir; deberá ampliarse la copia de trabajo o usarse una base de análisis que lea todas las filas.',
        'En liquidaciones, varias celdas de neto emitido, neto recalculado y pago verificado contienen fórmulas derivadas de los mismos importes de entrada. Los porcentajes describen la consistencia interna del libro; la comprobación documental independiente sigue siendo necesaria. La observación «Conforme» de LIQ-07 tampoco coincide con su clasificación de inconsistencia monetaria.',
        'El mismo código OBS-01 aparece en operaciones con intervalos superpuestos, por ejemplo planilla y movimientos de inventario. Debe documentarse si las horas provienen de observación directa, registros históricos o varios observadores. No se alteraron las horas originales.',
        'Las hojas de esta entrega agrupan algunos bloques de forma distinta a las fichas vigentes: insumos y eventos de merma están juntos, y el cierre tiene un saldo agregado. Se deberá conservar la correspondencia por indicador y confirmar los eventos únicos, los respaldos y los medios de pago antes de cerrar los resultados.',
    ]
    figures = generate(out, sheets, times, source)
    table_titles = [
        'Tiempos de registro y atención de pedidos',
        'Errores y atención correcta de pedidos',
        'Tiempo de registro de movimientos de inventario',
        'Exactitud, quiebres de stock y trazabilidad del inventario',
        'Tiempos de consolidación y ciclo de producción',
        'Cumplimiento de órdenes e integridad del registro de mermas',
        'Consumo, desviación y mermas de insumos',
        'Tiempos de cierre y elaboración de reportes de caja',
        'Movimientos de caja incorrectos',
        'Discrepancia absoluta del saldo de caja',
        'Tiempos de procesamiento de planilla y emisión de boletas',
        'Errores de cálculo y consistencia monetaria de liquidaciones',
    ]
    md = ['# Capítulo V. Resultados — borrador del pretest',intro,
          '## 5.1 Análisis descriptivo',
          'Los tiempos se presentan con número de casos, media, mediana, desviación estándar muestral (DE) y mínimo–máximo. Con un solo caso la DE no es estimable. Los porcentajes muestran numerador y denominador. Los registros revisados figuran como terminados o entregados; esto no acredita que representen todas las operaciones elegibles del día.']
    tex = [r'\chapter{Resultados}',intro,r'\section{Análisis descriptivo}',md[-1]]
    design_note = ('Se presentan 12 tablas descriptivas y 12 figuras, ordenadas por objetivo específico. '
                   'Las tablas resumen los indicadores; las figuras muestran los tiempos por caso y las proporciones con sus denominadores. '
                   'Las unidades son minutos (min), kilogramos (kg), soles (S/) y porcentajes (%). '
                   'La matriz completa de indicadores, columnas de Excel, números de tabla y figura y cambios favorables se encuentra en Diseno-tablas-figuras.pdf. '
                   'Todas las figuras muestran solo el pretest; el postest pendiente no se representa como cero.')
    md.append(design_note)
    def esc(s):
        return str(s).replace('&',r'\&').replace('%',r'\%').replace('_',r'\_')
    tex.append(esc(design_note))
    table_number=0
    for i,(title, text, tables, interpretation) in enumerate(sections,1):
        md += [f'### 5.1.{i} {title}',text]
        tex += [r'\subsection{'+esc(title)+'}',esc(text)]
        for headers, data in tables:
            table_number+=1
            caption=table_titles[table_number-1]
            md.append(f'**Tabla 5.{table_number}. {caption} (pretest)**')
            md.append('\n'.join(['| '+' | '.join(headers)+' |',
                                  '| '+' | '.join(['---']*len(headers))+' |']+
                                 ['| '+' | '.join(row)+' |' for row in data]))
            widths = ([4.9,0.6,1.4,1.6,2.1,2.5] if len(headers)==6 else
                      [9.5,2.0,2.4] if len(headers)==3 else [8.5,5.5])
            spec = ''.join(r'>{\RaggedRight\arraybackslash}p{'+str(w)+'cm}' for w in widths)
            tex += [r'\begingroup\singlespacing\small\setlength{\tabcolsep}{3pt}',
                    r'\begin{longtable}{'+spec+'}',
                    r'\caption{'+esc(caption)+' (pretest)'+r'}\\',r'\hline',
                    ' & '.join(r'\textbf{'+esc(h)+'}' for h in headers)+r'\\\hline\endhead']
            tex += [' & '.join(esc(c) for c in row)+r'\\' for row in data]
            tex += [r'\hline\end{longtable}',r'\noindent\textit{Nota.} Elaboración propia a partir del archivo de pretest suministrado. Sede Central, 27/10/2026.\endgroup']
        md += [interpretation]
        tex += [esc(interpretation)]
        for f in figures:
            if f['goal']!=i:
                continue
            md += [f"**Figura 5.{f['number']}. {f['title']} (pretest)**",
                   f"![{f['title']}](figuras/{f['file']}.png)", f['note']]
            tex += [r'\begin{figure}[H]\centering',r'\caption{'+esc(f['title'])+' (pretest)}',
                    r'\includegraphics[width=0.95\linewidth,height=0.54\textheight,keepaspectratio]{figuras/'+f['file']+'.pdf}',
                    r'\par\small\raggedright\textit{Nota.} '+esc(f['note'])+
                    ' Elaboración propia a partir del pretest suministrado. Sede Central, 27/10/2026.',
                    r'\end{figure}']
    md += ['## 5.2 Análisis inferencial']+inference
    tex += [r'\section{Análisis inferencial}']+[esc(p) for p in inference]
    future_headers=['Indicador principal (unidad)','n pre','Pretest','n post','Postest','Cambio','p / decisión']
    future_rows=[['Atención de pedidos (min)','10','25,70','Pend.','Pend.','Pend.','Pend.'],
                 ['Exactitud de inventario (%)','10','70,00','Pend.','Pend.','Pend.','Pend.'],
                 ['Consolidación de producción (min)','3','29,00','Pend.','Pend.','Pend.','Pend.'],
                 ['Cierre de caja (min)','1','35,00','Pend.','Pend.','Pend.','Pend.'],
                 ['Procesamiento de planilla (min)','1','220,00','Pend.','Pend.','Pend.','Pend.']]
    md += ['**Tabla 5.13. Diseño de la comparación de los indicadores principales**',
           '\n'.join(['| '+' | '.join(future_headers)+' |','| '+' | '.join(['---']*7)+' |']+
                     ['| '+' | '.join(r)+' |' for r in future_rows])]
    tex += [r'\begingroup\singlespacing\small\setlength{\tabcolsep}{3pt}',
            r'\begin{longtable}{p{4.5cm}p{.8cm}p{1.2cm}p{1cm}p{1.2cm}p{1.3cm}p{2cm}}',
            r'\caption{Diseño de la comparación de los indicadores principales}\\\hline',
            ' & '.join(esc(c) for c in future_headers)+r'\\\hline\endhead']
    tex += [' & '.join(esc(c) for c in r)+r'\\' for r in future_rows]
    tex += [r'\hline\end{longtable}\endgroup']
    future_note=('Pend. = pendiente de postest y evaluación de la validez del contraste. En tiempos se compara la media; '
                 'en inventario se compara el porcentaje. Cambio = postest menos pretest, en minutos o puntos porcentuales, según corresponda. '
                 'La tabla final incorporará también la prueba aplicada y el intervalo de confianza cuando sea estimable. '
                 'Los tiempos de cierre y planilla tienen solo una observación de pretest; la tabla no acredita suficiencia para inferencia.')
    md.append(future_note)
    tex.append(esc(future_note))
    md += ['## Notas de revisión previas a la integración']+['- '+p for p in quality]
    md += ['## Trazabilidad del cálculo',
           f'Archivo de origen: `{source.name}`. SHA-256: `{hashlib.sha256(source.read_bytes()).hexdigest()}`.',
           'Los tiempos y las clasificaciones derivadas se recalcularon a partir de los campos de origen y se contrastaron con los valores guardados de Excel. Las clasificaciones de observación se resumen tal como se consignaron. No se modificó el archivo fuente.',
           'Reproducción: `python TESIS/resultados/analizar_pretest.py /ruta/al/pretest.xlsx`. El script requiere Python con openpyxl. El borrador LaTeX se puede integrar mediante input cuando se defina su ubicación final.']
    (out/'capitulo-5-pretest.md').write_text('\n\n'.join(md)+'\n')
    (out/'capitulo-5-pretest.tex').write_text('\n\n'.join(tex)+'\n')
    design_document(out, figures, table_titles)
    (out/'revision-datos.json').write_text(json.dumps({
        'archivo':source.name,'sha256':hashlib.sha256(source.read_bytes()).hexdigest(),
        'registros_por_bloque':{k:len(v) for k,v in sheets.items()},
        'comprobaciones':len(checks),'series_tiempo_minutos':times,
        'observaciones_revision':quality},ensure_ascii=False,indent=2)+'\n')
    print(json.dumps({'comprobaciones':len(checks),'tiempos':{k:st.mean(v) for k,v in times.items()},
                      'consumo_previsto_kg':planned,'consumo_real_kg':actual,
                      'desviacion_kg':deviation,'merma_kg':waste,
                      'eventos_merma':events,'eventos_completos':complete},ensure_ascii=False,indent=2))


if __name__ == '__main__':
    main()
