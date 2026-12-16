"""Diseño trazable de figuras y gráficos editables a partir del pretest.

Usa PGFPlots (LaTeX), sin imágenes generativas ni datos simulados.
"""
from pathlib import Path
import subprocess

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Font, PatternFill, Alignment


def esc(value):
    return str(value).replace('&', r'\&').replace('%', r'\%').replace('_', r'\_')


def generate(out, sheets, times, source):
    folder = out / 'figuras'
    folder.mkdir(exist_ok=True)
    specs = []

    def panel(title, labels, series, unit, counts=None):
        return dict(title=title, labels=labels, series=series, unit=unit, counts=counts)

    def figure(goal, title, panels, note):
        specs.append(dict(goal=goal, title=title, panels=panels, note=note,
                          number=len(specs)+1, file=f'figura-{len(specs)+1:02}'))

    r = sheets['VD1_Pedidos']
    figure(1, 'Tiempos de registro y atención por pedido', [panel('10 pedidos observados',
           [x['I'] for x in r], [('Registro',times['VD1_PedidosP']),
                                ('Atención total',times['VD1_PedidosQ'])], 'min')],
           'La atención total incluye el registro: las dos barras no se suman. Cada categoría representa un pedido. Menor tiempo es la dirección favorable del indicador principal.')
    figure(1,'Errores y atención correcta de pedidos',[panel('Resultados de los 10 pedidos',
           ['Con errores','Atendidos correctamente'],[('Pretest',[20,80])],'%', ['2/10','8/10'])],
           'Cada barra usa 10 pedidos como denominador. Menos errores y mayor atención correcta son favorables. Los dos campos se registran por separado en la ficha.')
    r=sheets['VD2A_Movimientos']
    figure(2,'Tiempo de registro por movimiento de inventario',[panel('8 movimientos observados',
           [x['I'] for x in r],[('Registro',times['VD2A_MovimientosT'])],'min')],
           'Tiempo desde el movimiento físico hasta su registro. Media: 15,25 minutos; cada barra es un movimiento.')
    figure(2,'Exactitud, quiebres de stock y trazabilidad del inventario',[panel('Denominadores por tipo de operación',
           ['Conteos exactos','Requerimientos con quiebre','Movimientos trazables'],
           [('Pretest',[70,100*2/6,100])],'%', ['7/10','2/6','8/8'])],
           'Los denominadores son distintos. Mayor exactitud y trazabilidad son favorables; menor frecuencia de quiebres es favorable. La trazabilidad corresponde a lo declarado en el archivo.')
    figure(3,'Tiempos de consolidación y ciclo de producción',[
           panel('A. Consolidación de requerimientos (n = 3)',[r['I'] for r in sheets['VD3A_Consolidaciones']],
                 [('Consolidación',times['VD3A_ConsolidacionesM'])],'min'),
           panel('B. Ciclo por lote (n = 5)',[r['J'] for r in sheets['VD3B_Lotes']],
                 [('Ciclo',times['VD3B_LotesO'])],'min')],
           'Los paneles tienen escalas independientes. La consolidación es el indicador principal (media: 29,00 min). Los lotes corresponden a productos y cantidades distintos; su duración no es un ranking de eficiencia.')
    figure(3,'Cumplimiento de órdenes e integridad del registro de mermas',[panel('Resultados de producción',
           ['Órdenes cumplidas','Eventos con registro íntegro'],[('Pretest',[60,100*6/7])],'%', ['3/5','6/7'])],
           'Cumplir una orden exige cantidad y plazo. La integridad se calcula con los conteos de eventos consignados y requiere confirmar códigos únicos. Mayor porcentaje es favorable en ambos indicadores.')
    r=sheets['VD3D_Insumos']
    figure(3,'Consumo previsto, consumo real y merma por lote e insumo',[panel('10 registros de consumo; todas las cantidades en kg',
           [x['I']+' / '+x['J'] for x in r],
           [('Previsto',[x['L'] for x in r]),('Real',[x['M'] for x in r]),('Merma',[x['N'] for x in r])],'kg')],
           'Consumo previsto total: 21,85 kg; real: 22,80 kg. Desviación absoluta: 0,95 kg (4,35 % del previsto); merma: 0,85 kg (3,73 % del consumo real). La merma es parte del consumo real y no debe sumarse a él. Acercar el consumo al previsto requiere conservar la cantidad y calidad producidas.')
    figure(4,'Duración del cierre y de los reportes de caja',[panel('Una observación por barra',
           ['Cierre CIE-01','Reporte REP-01','Reporte REP-02'],[('Duración',[35,22,22])],'min')],
           'El cierre es el indicador principal; solo se observó uno. Los reportes son operaciones distintas. No se estiman intervalos ni dispersión del cierre con un único caso.')
    figure(4,'Discrepancia absoluta del saldo de caja',[panel('Cierre CIE-01 (n = 1)',
           ['Diferencia absoluta'],[('Pretest',[5])],'S/')],
           'Saldo registrado: S/ 1850,50; saldo verificado: S/ 1845,50. La diferencia absoluta es S/ 5,00; no expresa por sí sola su causa. Menor discrepancia es favorable.')
    figure(4,'Movimientos de caja correctos e incorrectos',[panel('10 movimientos revisados',
           ['Incorrectos','Sin error registrado'],[('Pretest',[20,80])],'%', ['2/10','8/10'])],
           'El indicador de la tesis es la cantidad y porcentaje de movimientos incorrectos. Se muestra su complemento para facilitar la lectura. Un error fue de importe y otro de medio de pago.')
    figure(5,'Procesamiento de planilla y emisión de boletas',[
           panel('A. Procesamiento del periodo (n = 1)', ['Septiembre 2026'],[('Procesamiento',[220])],'min'),
           panel('B. Emisión de boletas (n = 8)',[r['J'] for r in sheets['VD5B_Liquidaciones']],
                 [('Emisión',times['VD5B_LiquidacionesW'])],'min')],
           'Los paneles tienen escalas independientes. La unidad del procesamiento es el periodo; la de emisión es la boleta. Ocho liquidaciones no son ocho periodos. Tiempo medio de emisión: 8,00 min.')
    figure(5,'Errores de cálculo y consistencia monetaria de liquidaciones',[panel('8 liquidaciones revisadas',
           ['Con error de cálculo','Consistentes según Excel'],[('Pretest',[37.5,50])],'%', ['3/8','4/8'])],
           'Menor porcentaje de errores y mayor consistencia son favorables. La segunda barra compara importes del Excel; la consistencia completa con asistencia y pagos exige revisión documental independiente.')

    # Todos los valores de las figuras se vinculan con cálculos verificados.
    # Comprobar también los valores resumidos usados en los gráficos.
    assert sum(r['N']=='Sí' for r in sheets['VD1_Pedidos']) == 2
    assert sum(r['O']=='Sí' for r in sheets['VD1_Pedidos']) == 8
    assert sum(r['N']=='Sí' for r in sheets['VD2B_Conteos']) == 7
    assert sum(r['O']=='Sí' for r in sheets['VD2C_Requerimientos']) == 2
    assert sum(r['S']=='Sí' for r in sheets['VD2A_Movimientos']) == 8
    assert sum(r['P']=='Sí' for r in sheets['VD3C_Ordenes']) == 3
    assert sum(r['O'] for r in sheets['VD3D_Insumos']) == 7
    assert sum(r['P'] for r in sheets['VD3D_Insumos']) == 6
    assert times['VD4A_CierresP'] == [35]
    assert times['VD4C_ReportesM'] == [22,22]
    assert times['VD5A_PlanillaO'] == [220]
    assert sum(r['Q']=='Sí' for r in sheets['VD4B_Movimientos']) == 2
    assert sum(r['U']=='Sí' for r in sheets['VD5B_Liquidaciones']) == 3
    assert sum(r['V']=='Sí' for r in sheets['VD5B_Liquidaciones']) == 4

    wb=Workbook()
    guide=wb.active
    guide.title='Diseño'
    guide.append(['DISEÑO DE FIGURAS — PRETEST'])
    guide.append(['Fuente',source.name])
    guide.append(['Alcance','Sede Central; 27/10/2026; solo pretest'])
    guide.append(['Lectura','min = minutos; kg = kilogramos; S/ = soles; % = porcentaje'])
    guide.append(['Comparación futura','Postest pendiente: no se representa como cero.'])
    guide.append(['Objetivo','Figura','Título','Unidad','Hoja con gráfico'])
    inventory_sheet=wb.create_sheet('Indicadores')
    inventory_sheet.append(['Objetivo','Indicador de la tesis','Unidad','Origen en Excel','Tabla','Figura','Cambio favorable'])
    for goal,indicator,unit,origin,table,fig,direction in INVENTORY:
        inventory_sheet.append([goal,indicator,unit,origin,f'5.{table}',f'5.{fig}',direction])
    inventory_sheet.auto_filter.ref=inventory_sheet.dimensions
    inventory_sheet.column_dimensions['F'].width=12
    inventory_sheet.column_dimensions['G'].width=35

    for fig in specs:
        guide.append([fig['goal'],fig['number'],fig['title'],
                      ', '.join(dict.fromkeys(p['unit'] for p in fig['panels'])),f"F{fig['number']:02}"])
        sheet=wb.create_sheet(f"F{fig['number']:02}")
        sheet.append([f"Figura {fig['number']}. {fig['title']}"])
        sheet.append(['Nota',fig['note']])
        row=4
        parts=[r'\documentclass[border=8pt]{standalone}',r'\usepackage[utf8]{inputenc}',
               r'\usepackage[T1]{fontenc}',r'\usepackage{newtxtext,newtxmath}',
               r'\usepackage{pgfplots}',r'\pgfplotsset{compat=1.18}',
               r'\definecolor{azul}{HTML}{285879}',r'\definecolor{verde}{HTML}{5B8A72}',
               r'\definecolor{ocre}{HTML}{C38A3E}',r'\begin{document}',
               r'\begin{minipage}{16cm}\centering']
        for p in fig['panels']:
            sheet.cell(row,1,p['title'])
            row+=1
            sheet.cell(row,1,'Caso / indicador')
            for j,(label,values) in enumerate(p['series'],2):
                assert len(values)==len(p['labels'])
                sheet.cell(row,j,f'{label} ({p["unit"]})')
            if p['counts']: sheet.cell(row,len(p['series'])+2,'Casos/total')
            for i,label in enumerate(p['labels'],row+1):
                sheet.cell(i,1,label)
                for j,(_,values) in enumerate(p['series'],2):
                    sheet.cell(i,j,values[i-row-1])
                if p['counts']: sheet.cell(i,len(p['series'])+2,p['counts'][i-row-1])
            chart=BarChart()
            chart.type='bar'
            chart.style=10
            chart.title=p['title']
            # En OOXML, y_axis es el eje numérico también al usar barras horizontales.
            chart.y_axis.title=p['unit']
            chart.x_axis.title='Caso / indicador'
            chart.y_axis.scaling.min=0
            if p['unit']=='%': chart.y_axis.scaling.max=100
            chart.grouping='clustered'
            chart.overlap=0
            chart.add_data(Reference(sheet,min_col=2,max_col=len(p['series'])+1,
                                     min_row=row,max_row=row+len(p['labels'])),titles_from_data=True)
            chart.set_categories(Reference(sheet,min_col=1,min_row=row+1,max_row=row+len(p['labels'])))
            chart.width=24
            chart.height=max(8,len(p['labels'])*0.7)
            chart.dataLabels=DataLabelList()
            chart.dataLabels.showVal=True
            sheet.add_chart(chart,f'G{row}')
            row+=max(22,len(p['labels'])+5)
            n=len(p['labels'])
            labels=[esc(x)+((' ('+p['counts'][i]+')') if p['counts'] else '') for i,x in enumerate(p['labels'])]
            maxval=max(v for _,values in p['series'] for v in values)
            height=max(4.3,n*(0.95 if len(p['series'])==3 else 0.65)+1.6)
            xmax=100 if p['unit']=='%' else maxval*1.20
            parts += [r'{\small\textbf{'+esc(p['title'])+r'}}\par\medskip',r'\begin{tikzpicture}',
                      r'\begin{axis}[xbar,width=10.4cm,height='+str(height)+'cm,',
                      r'xmin=0,xmax='+str(xmax)+',ymin=-0.7,ymax='+str(n-0.3)+r',y dir=reverse,',
                      'ytick={'+','.join(map(str,range(n)))+'},',
                      'yticklabels={'+','.join('{'+x+'}' for x in labels)+'},',
                      r'xlabel={'+esc(p['unit'])+r'},axis lines=left,xmajorgrids=true,',
                      r'grid style={gray!20},tick label style={font=\small},',
                      r'legend style={at={(0.5,0)},yshift=-40pt,anchor=north,legend columns=-1,draw=none,font=\small},legend image code/.code={\draw[#1] (0cm,-0.08cm) rectangle (0.25cm,0.08cm);},',
                      r'nodes near coords,nodes near coords style={font=\scriptsize,/pgf/number format/.cd,fixed,precision=2,use comma},',
                      r'bar width='+('5' if len(p['series'])>1 else '9')+r'pt]']
            for j,(label,values) in enumerate(p['series']):
                color=['azul','verde','ocre'][j]
                parts += [r'\addplot[fill='+color+',draw=none] coordinates {'+
                          ' '.join(f'({v:.8f},{i})' for i,v in enumerate(values))+'};']
                if len(p['series'])>1:
                    parts += [r'\addlegendentry{'+esc(label)+'}']
            parts += [r'\end{axis}\end{tikzpicture}\par\vspace{1.0cm}']
        parts += [r'\end{minipage}',r'\end{document}']
        (folder/(fig['file']+'.tex')).write_text('\n'.join(parts))
        result=subprocess.run(['pdflatex','-interaction=nonstopmode','-halt-on-error',fig['file']+'.tex'],
                              cwd=folder,capture_output=True,text=True)
        if result.returncode:
            raise RuntimeError(result.stdout[-2500:])
        subprocess.run(['pdftoppm','-singlefile','-scale-to','1800','-png',
                        str(folder/(fig['file']+'.pdf')),str(folder/fig['file'])],check=True)

    for s in wb:
        s.freeze_panes='B7' if s==guide else 'B6'
        s.column_dimensions['A'].width=46
        s.column_dimensions['B'].width=30
        s.column_dimensions['C'].width=65 if s==guide else 24
        s.column_dimensions['D'].width=24
        s.column_dimensions['E'].width=25
        s.row_dimensions[2].height=60
        for cells in s:
            for c in cells:
                c.alignment=Alignment(vertical='top',wrap_text=True)
                if c.row==1:
                    c.font=Font(bold=True,color='FFFFFF',size=12)
                    c.fill=PatternFill('solid',fgColor='285879')
                elif isinstance(c.value,(int,float)):
                    c.number_format='0.00'
    wb.save(out/'Graficos-pretest.xlsx')
    return specs


# Un indicador por fila: vínculo entre la matriz de la tesis, Excel y diseño.
INVENTORY = [
 (1,'Tiempo de registro de pedidos','min','VD1_Pedidos: K→L; P',1,1,'Menor'),
 (1,'Tiempo de atención de pedidos (principal)','min','VD1_Pedidos: K→M; Q',1,1,'Menor'),
 (1,'Cantidad y porcentaje de pedidos con errores','pedidos; %','VD1_Pedidos: N',2,2,'Menor'),
 (1,'Pedidos atendidos correctamente','% (pedidos)','VD1_Pedidos: O',2,2,'Mayor'),
 (2,'Tiempo de registro de movimientos','min','VD2A_Movimientos: M→N; T',3,3,'Menor'),
 (2,'Exactitud del inventario (principal)','% (conteos)','VD2B_Conteos: L, M; N',4,4,'Mayor'),
 (2,'Cantidad y porcentaje de requerimientos con quiebre','requerimientos; %','VD2C_Requerimientos: M, N; O',4,4,'Menor'),
 (2,'Movimientos trazables','% (movimientos)','VD2A_Movimientos: S',4,4,'Mayor'),
 (3,'Tiempo de consolidación (principal)','min','VD3A_Consolidaciones: K→L; M',5,5,'Menor'),
 (3,'Tiempo de ciclo por lote','min','VD3B_Lotes: K→L; O',5,5,'Menor, con carga comparable'),
 (3,'Órdenes de producción cumplidas','% (órdenes)','VD3C_Ordenes: K, M, N, O; P',6,6,'Mayor'),
 (3,'Desviación del consumo de insumos','kg; %','VD3D_Insumos: L, M; Q, R',7,7,'Menor desviación'),
 (3,'Cantidad y porcentaje de mermas','kg; %','VD3D_Insumos: M, N; S',7,7,'Menor, con verificación'),
 (3,'Eventos de merma con registro íntegro','% (eventos)','VD3D_Insumos: O, P; T',6,6,'Mayor'),
 (4,'Tiempo de cierre (principal)','min','VD4A_Cierres: L→M; P',8,8,'Menor'),
 (4,'Discrepancia absoluta del saldo','S/','VD4A_Cierres: N, O; Q',10,9,'Menor'),
 (4,'Cantidad y porcentaje de movimientos incorrectos','movimientos; %','VD4B_Movimientos: M, N, O; Q',9,10,'Menor'),
 (4,'Tiempo de elaboración de reportes','min','VD4C_Reportes: K→L; M',8,8,'Menor'),
 (5,'Tiempo de procesamiento (principal)','min','VD5A_Planilla: M→N; O',11,11,'Menor, con carga comparable'),
 (5,'Cantidad y porcentaje de liquidaciones con error','liquidaciones; %','VD5B_Liquidaciones: L:O; T, U',12,12,'Menor'),
 (5,'Tiempo de emisión de boletas','min','VD5B_Liquidaciones: R→S; W',11,11,'Menor'),
 (5,'Consistencia con asistencia y pagos','% (liquidaciones)','VD5B_Liquidaciones: O, P, Q; V y respaldo de asistencia',12,12,'Mayor; cobertura parcial actual'),
]


def design_document(out, specs, table_titles):
    names=['pedidos','inventarios','producción','cajas','planilla']
    md=['# Diseño de tablas y figuras del capítulo V',
        'Propuesta para la revisión del profesor: se identifican 12 tablas descriptivas, 12 figuras y una tabla inferencial prevista. La numeración es provisional dentro del capítulo de resultados. Cada indicador de la matriz de la variable dependiente tiene una tabla y una figura asignadas.',
        'Los gráficos muestran exclusivamente el pretest de la sede Central del 27/10/2026. El postest está pendiente y nunca se representa como cero. Los indicadores principales evalúan cada objetivo; los complementarios ayudan a interpretar tiempos, errores y control.']
    tex=[r'\chapter*{Diseño de tablas y figuras}',esc(md[1]),esc(md[2])]
    md += ['## Tablas previstas', '| Tabla | Título |', '| --- | --- |']
    tex += [r'\section*{Tablas previstas}',r'\begingroup\singlespacing\small',
            r'\begin{longtable}{p{1.5cm}>{\RaggedRight\arraybackslash}p{12.5cm}}',
            r'\hline Tabla & Título\\\hline\endhead']
    for n,title in enumerate(table_titles+['Comparación de los indicadores principales: diseño inferencial'],1):
        md.append(f'| 5.{n} | {title} |')
        tex.append(f'5.{n} & '+esc(title)+r'\\')
    tex += [r'\hline\end{longtable}\endgroup']
    rules='Se usarán barras horizontales desde cero, etiquetas de valores y unidades explícitas. Los porcentajes tendrán escala de 0 a 100 y su numerador/denominador. Los minutos, porcentajes, kilogramos y soles se presentan en ejes separados. Las figuras con dos paneles indican sus escalas independientes. No se usarán gráficos tridimensionales. Los tiempos por caso conservarán los códigos de operación; la estadística resumida estará en las tablas. Con n = 1 se mostrará el valor observado, sin desviación estándar ni intervalo inventado.'
    md += ['## Criterios del diseño',rules]
    tex += [r'\section*{Criterios del diseño}',esc(rules)]
    for goal,name in enumerate(names,1):
        objective=f'Objetivo específico {goal}: determinar el impacto de ERP VS en la gestión de {name}.'
        md += ['## '+objective,'| Indicador | Unidad | Origen en Excel | Tabla | Figura | Cambio favorable |',
               '| --- | --- | --- | --- | --- | --- |']
        tex += [r'\section*{'+esc(objective)+'}',r'\begingroup\singlespacing\small\setlength{\tabcolsep}{3pt}',
                r'\begin{longtable}{>{\RaggedRight\arraybackslash}p{3.6cm}>{\RaggedRight\arraybackslash}p{1.5cm}>{\RaggedRight\arraybackslash}p{4.7cm}p{1.1cm}p{1.1cm}>{\RaggedRight\arraybackslash}p{2cm}}',
                r'\hline Indicador & Unidad & Origen en Excel & Tabla & Figura & Cambio\\\hline\endhead']
        for g,indicator,unit,origin,table,fig,direction in INVENTORY:
            if g!=goal: continue
            md.append(f'| {indicator} | {unit} | {origin} | 5.{table} | 5.{fig} | {direction} |')
            compact_unit=unit
            for word in ['pedidos','conteos','requerimientos','movimientos','órdenes','eventos','liquidaciones']:
                compact_unit=compact_unit.replace(word,'casos')
            cells=[indicator,compact_unit,origin.replace('→',' a '),f'5.{table}',f'5.{fig}',direction]
            tex.append(' & '.join(esc(v).replace(r'\_',r'\_\allowbreak ') for v in cells)+r'\\[4pt]')
        tex += [r'\hline\end{longtable}\endgroup']
        for f in specs:
            if f['goal']!=goal: continue
            md += [f"### Figura 5.{f['number']}. {f['title']}",f['note'],
                   f"![Figura 5.{f['number']}](figuras/{f['file']}.png)"]
            tex += [r'\begin{figure}[H]',r'\noindent\textbf{Figura 5.'+str(f['number'])+'}. '+esc(f['title']),
                    r'\begin{center}\includegraphics[width=0.92\linewidth,height=0.56\textheight,keepaspectratio]{figuras/'+f['file']+r'.pdf}\end{center}',
                    r'{\small '+esc(f['note'])+'}',r'\end{figure}']
    future='La tabla 5.13 se reserva para los cinco contrastes principales. Tendrá una fila por objetivo y las columnas: objetivo/indicador, unidad, n pretest, resultado pretest, n postest, resultado postest, cambio (postest menos pretest), intervalo de confianza, prueba aplicada, valor p y decisión. En indicadores porcentuales, el cambio se expresará en puntos porcentuales. En tiempos, se expresará en minutos. El umbral previsto en la metodología es 0,01 por contraste. Las celdas sin postest dirán «Pendiente». Los indicadores complementarios no generan automáticamente contrastes adicionales.'
    md += ['## Diseño del análisis inferencial',future]
    tex += [r'\section*{Diseño del análisis inferencial}',esc(future)]
    (out/'Diseno-tablas-figuras.md').write_text('\n\n'.join(md[:]))
    # Corregir separación entre filas de tablas Markdown.
    p=out/'Diseno-tablas-figuras.md'
    p.write_text(p.read_text().replace(' |\n\n|',' |\n|'))
    preamble=(out/'Borrador-resultados.tex').read_text().split(r'\begin{document}')[0]
    (out/'Diseno-tablas-figuras.tex').write_text(preamble+r'\begin{document}'+'\n'+'\n\n'.join(tex)+r'\end{document}')
