import os, re, shutil, zipfile, json
from pathlib import Path
import numpy as np,pandas as pd
from scipy import stats
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment
from openpyxl.chart import BarChart,LineChart,Reference
from openpyxl.worksheet.datavalidation import DataValidation
from reportlab.platypus import SimpleDocTemplate,Paragraph,Spacer,Table,TableStyle,Image,PageBreak,KeepTogether
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet,ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.units import cm
ROOT=Path(__file__).resolve().parent.parent;ROOT.mkdir(exist_ok=True)
for name in ['datos_originales','datos_procesados','graficos','codigo']:(ROOT/name).mkdir(exist_ok=True)
files=['olist_customers_dataset.csv','olist_order_items_dataset.csv','olist_products_dataset.csv','olist_orders_dataset.csv','olist_order_reviews_dataset.csv','POP2017_20220905.xls']
for f in files:
    assert (ROOT/'datos_originales'/f).exists(), f'Falta archivo original: {f}'
C,I,P,O,R=[pd.read_csv(ROOT/'datos_originales'/f) for f in files[:5]]
raw=pd.read_excel(ROOT/'datos_originales'/files[5],sheet_name='BRASIL_E_UFs',header=None)
names=['Rondônia','Acre','Amazonas','Roraima','Pará','Amapá','Tocantins','Maranhão','Piauí','Ceará','Rio Grande do Norte','Paraíba','Pernambuco','Alagoas','Sergipe','Bahia','Minas Gerais','Espírito Santo','Rio de Janeiro','São Paulo','Paraná','Santa Catarina','Rio Grande do Sul','Mato Grosso do Sul','Mato Grosso','Goiás','Distrito Federal']
codes=['RO','AC','AM','RR','PA','AP','TO','MA','PI','CE','RN','PB','PE','AL','SE','BA','MG','ES','RJ','SP','PR','SC','RS','MS','MT','GO','DF']
mapstate=dict(zip(names,codes))
state=raw[raw[0].isin(names)][[0,2]].copy();state.columns=['nombre_estado_ibge','poblacion_2017'];state['customer_state']=state.nombre_estado_ibge.map(mapstate)
state['poblacion_2017']=state.poblacion_2017.map(lambda x:int(re.sub('[^0-9]','',str(x))))
assert len(state)==27 and state.customer_state.nunique()==27
state.to_csv(ROOT/'datos_procesados'/'ibge_estados_limpio.csv',index=False)
# 1 item = 1 row. Review duplicates reduced to one review per order, earliest recorded.
R['review_creation_date']=pd.to_datetime(R.review_creation_date,errors='coerce')
R=R.sort_values(['order_id','review_creation_date','review_id']).drop_duplicates('order_id',keep='first')
for c in ['order_purchase_timestamp','order_approved_at','order_delivered_carrier_date','order_delivered_customer_date','order_estimated_delivery_date']:
 O[c]=pd.to_datetime(O[c],errors='coerce')
for c in ['shipping_limit_date']:I[c]=pd.to_datetime(I[c],errors='coerce')
D=I.merge(O,on='order_id',how='left',validate='many_to_one',indicator=True)
assert (D['_merge']=='both').all();D.drop(columns='_merge',inplace=True)
D=D.merge(C,on='customer_id',how='left',validate='many_to_one')
D=D.merge(P,on='product_id',how='left',validate='many_to_one')
D=D.merge(R[['order_id','review_score']],on='order_id',how='left',validate='many_to_one')
D=D.merge(state,on='customer_state',how='left',validate='many_to_one')
assert len(D)==len(I) and D.poblacion_2017.notna().all()
D['importe_linea']=D.price+D.freight_value
D['fecha_compra']=D.order_purchase_timestamp.dt.date
D['anio']=D.order_purchase_timestamp.dt.year
D['mes']=D.order_purchase_timestamp.dt.to_period('M').astype(str)
D['mes_num']=D.order_purchase_timestamp.dt.month
D['dia_semana']=D.order_purchase_timestamp.dt.day_name()
D['plazo_entrega_dias']=(D.order_delivered_customer_date-D.order_purchase_timestamp).dt.total_seconds()/86400
D['dias_vs_previsto']=(D.order_delivered_customer_date-D.order_estimated_delivery_date).dt.total_seconds()/86400
D['entrega_tardia']=np.where(D.dias_vs_previsto.notna(),D.dias_vs_previsto>0,np.nan)
D['volumen_cm3']=D.product_length_cm*D.product_height_cm*D.product_width_cm
D['peso_kg']=D.product_weight_g/1000
D['precio_por_kg']=D.price/D.peso_kg.replace(0,np.nan)
D['tiene_valoracion']=D.review_score.notna()
D['categoria']=D.product_category_name.fillna('sin_categoria')
D['cliente_recurrente']=D.customer_unique_id.map(C.groupby('customer_unique_id').customer_id.nunique()).gt(1)
# suspicious/invalid are flagged, not silently removed
D['importe_invalido']=D.price.lt(0)|D.freight_value.lt(0)|D.price.isna()
D['plazo_invalido']=D.plazo_entrega_dias.lt(0)
D['venta_analizable']=(D.order_status=='delivered')&(~D.importe_invalido)&(~D.plazo_invalido)
D['importe_analizable']=D.importe_linea.where(D.venta_analizable,0)
D['pedido_analizable']=D.order_id.where(D.venta_analizable)
D.to_csv(ROOT/'datos_procesados'/'olist_ibge_unificado.csv',index=False)
assert len(D)>=50000 and len(D.columns)>=20
# stats: order-level avoid item multiplicity
orders=D.groupby('order_id',as_index=False).agg(importe=('importe_analizable','sum'),cliente=('customer_unique_id','first'),estado=('customer_state','first'),poblacion=('poblacion_2017','first'),fecha=('order_purchase_timestamp','first'),review=('review_score','first'),tardia=('entrega_tardia','first'),plazo=('plazo_entrega_dias','first'),estado_pedido=('order_status','first'),n_items=('order_item_id','size'))
valid=orders[orders.estado_pedido.eq('delivered')].copy()
monthly=D[D.venta_analizable].groupby('mes',as_index=False).agg(importe=('importe_analizable','sum'),unidades=('order_item_id','size'),pedidos=('order_id','nunique'))
regions=valid.groupby('estado',as_index=False).agg(pedidos=('order_id','size'),importe=('importe','sum'),poblacion=('poblacion','first'),valoracion=('review','mean'))
regions['pedidos_por_100mil_hab']=regions.pedidos/regions.poblacion*100000
cats=D[D.venta_analizable].groupby('categoria',as_index=False).agg(importe=('importe_analizable','sum'),articulos=('order_item_id','size')).sort_values('importe',ascending=False)
quality=pd.DataFrame([{'indicador':'filas originales items','valor':len(I)},{'indicador':'filas unificadas','valor':len(D)},{'indicador':'columnas unificadas','valor':len(D.columns)},{'indicador':'pedidos unicos','valor':D.order_id.nunique()},{'indicador':'pedidos entregados','valor':len(valid)},{'indicador':'valoracion ausente filas','valor':int(D.review_score.isna().sum())},{'indicador':'entrega ausente filas','valor':int(D.order_delivered_customer_date.isna().sum())},{'indicador':'poblacion sin correspondencia','valor':int(D.poblacion_2017.isna().sum())},{'indicador':'importe invalido','valor':int(D.importe_invalido.sum())},{'indicador':'plazo negativo','valor':int(D.plazo_invalido.sum())},{'indicador':'valoraciones repetidas en origen','valor':int(pd.read_csv(ROOT/'datos_originales'/'olist_order_reviews_dataset.csv').order_id.duplicated().sum())}])
# stats
v=valid[['importe','review']].dropna();r_price,p_price=stats.spearmanr(v.importe,v.review)
a=valid.loc[valid.tardia==1,'review'].dropna();b=valid.loc[valid.tardia==0,'review'].dropna()
u,p_late=stats.mannwhitneyu(a,b,alternative='two-sided')
r_pop,p_pop=stats.spearmanr(regions.poblacion,regions.pedidos)
stat=pd.DataFrame([['Spearman importe del pedido vs valoracion',r_price,p_price,len(v)],['Mann-Whitney valoracion tardia vs puntual',u,p_late,len(a)+len(b)],['Spearman poblacion estatal vs pedidos',r_pop,p_pop,len(regions)]],columns=['prueba','estadistico','p_valor','n'])
for name,df in [('pedidos_agregados.csv',orders),('ventas_mensuales.csv',monthly),('ventas_estados.csv',regions),('categorias.csv',cats),('calidad.csv',quality),('pruebas_estadisticas.csv',stat)]:df.to_csv(ROOT/'datos_procesados'/name,index=False)
plt.rcParams.update({'font.size':10})
def chart(name,func):
 fig,ax=plt.subplots(figsize=(9,4.6));func(ax);fig.tight_layout();fig.savefig(ROOT/'graficos'/name,dpi=145);plt.close(fig)
chart('01_ventas_mensuales.png',lambda ax:(ax.plot(monthly.mes,monthly.importe,color='#0e7490',marker='o'),ax.tick_params(axis='x',rotation=70),ax.set_title('Importe de artículos entregados por mes'),ax.set_ylabel('R$')))
chart('02_top_categorias.png',lambda ax:(ax.barh(cats.head(10).categoria[::-1],cats.head(10).importe[::-1],color='#0e7490'),ax.set_title('Top 10 categorías por importe'),ax.set_xlabel('R$')))
chart('03_estados.png',lambda ax:(ax.bar(regions.sort_values('pedidos',ascending=False).head(12).estado,regions.sort_values('pedidos',ascending=False).head(12).pedidos,color='#0e7490'),ax.set_title('Pedidos entregados por estado'),ax.set_ylabel('Pedidos')))
chart('04_valoracion_retraso.png',lambda ax:(ax.boxplot([a,b],labels=['Tardía','En plazo'],showfliers=False),ax.set_title('Valoración según puntualidad de entrega'),ax.set_ylabel('Puntuación (1–5)')))
chart('05_poblacion_pedidos.png',lambda ax:(ax.scatter(regions.poblacion,regions.pedidos,color='#0e7490'),ax.set_title('Población estatal y pedidos entregados'),ax.set_xlabel('Habitantes (2017)'),ax.set_ylabel('Pedidos')))
chart('06_importe_pedidos.png',lambda ax:(ax.hist(valid.importe.clip(upper=valid.importe.quantile(.99)),bins=45,color='#0e7490'),ax.set_title('Distribución del importe por pedido (percentil 99)'),ax.set_xlabel('R$')))
# workbook dashboard aggregate table with dropdown and SUMIFS formulas (responsive in Excel)
w=Workbook();dash=w.active;dash.title='DASHBOARD';raws=w.create_sheet('DATOS_UNIFICADOS');mon=w.create_sheet('MENSUAL');reg=w.create_sheet('ESTADOS');cat=w.create_sheet('CATEGORIAS');q=w.create_sheet('CALIDAD');tests=w.create_sheet('ESTADISTICA');src=w.create_sheet('FUENTES')
navy='17324D';teal='087E8B'
def heading(ws,headers):
 ws.append(headers);ws.freeze_panes='A2';ws.auto_filter.ref=f'A1:{ws.cell(1,len(headers)).column_letter}{ws.max_row}'
 for cell in ws[1]:cell.fill=PatternFill('solid',fgColor=navy);cell.font=Font(color='FFFFFF',bold=True);cell.alignment=Alignment(wrap_text=True)
 ws.row_dimensions[1].height=31
for ws,df in [(mon,monthly),(reg,regions),(cat,cats),(q,quality),(tests,stat)]:
 heading(ws,list(df.columns))
 for row in df.itertuples(index=False,name=None):ws.append([None if pd.isna(v) else v for v in row])
 for j in range(1,len(df.columns)+1):ws.column_dimensions[ws.cell(1,j).column_letter].width=22 if j<3 else 19
# keep all 112650 records with manageable width and formatting
cols=['order_id','order_item_id','product_id','customer_id','customer_state','customer_city','poblacion_2017','order_status','order_purchase_timestamp','order_delivered_customer_date','order_estimated_delivery_date','price','freight_value','importe_linea','importe_analizable','review_score','entrega_tardia','plazo_entrega_dias','categoria','product_weight_g','product_length_cm','product_height_cm','product_width_cm','cliente_recurrente','venta_analizable','mes','anio','mes_num','dia_semana','dias_vs_previsto','volumen_cm3','peso_kg','tiene_valoracion','importe_invalido','plazo_invalido']
heading(raws,cols)
for row in D[cols].itertuples(index=False,name=None):
 raws.append([None if pd.isna(v) else (v.to_pydatetime() if isinstance(v,pd.Timestamp) else (int(v) if isinstance(v,np.integer) else float(v) if isinstance(v,np.floating) else bool(v) if isinstance(v,np.bool_) else v)) for v in row])
for j in range(1,len(cols)+1):raws.column_dimensions[raws.cell(1,j).column_letter].width=17 if j not in (1,3,4,9,10,11) else 23
raws.sheet_view.showGridLines=False
# Dashboard dynamic state filter based on state aggregates
for row in [('PROYECTO EDA | COMERCIO ELECTRÓNICO OLIST + IBGE',),('Datos reales · 2016–2018 · Brasil',),('',),('Estado seleccionado','TODOS'),('',),('INDICADOR','VALOR'),('Pedidos entregados',None),('Importe entregado (R$)',None),('Ticket medio (R$)',None),('Valoración media',None),('Población del estado (2017)',None),('',),('INTERPRETACIÓN','Los indicadores responden al selector de estado. Los gráficos muestran totales globales.'),('IMPORTANTE','Importe de artículos + envío; no es beneficio. Pedidos = pedidos únicos.'),('FUENTES','Olist Kaggle + IBGE población 2017')]:dash.append(row)
dash['B7']="=IF(B4=\"TODOS\",SUM(ESTADOS!B2:B28),SUMIF(ESTADOS!A2:A28,B4,ESTADOS!B2:B28))"
dash['B8']="=IF(B4=\"TODOS\",SUM(ESTADOS!C2:C28),SUMIF(ESTADOS!A2:A28,B4,ESTADOS!C2:C28))"
dash['B9']='=IFERROR(B8/B7,0)'
dash['B10']='=IF(B4="TODOS",AVERAGE(ESTADOS!E2:E28),IFERROR(INDEX(ESTADOS!E2:E28,MATCH(B4,ESTADOS!A2:A28,0)),0))'
dash['B11']='=IF(B4="TODOS",SUM(ESTADOS!D2:D28),IFERROR(INDEX(ESTADOS!D2:D28,MATCH(B4,ESTADOS!A2:A28,0)),0))'
dash['A17']='ESTADOS DISPONIBLES';dash['A18']='TODOS'
for idx,code in enumerate(sorted(codes),19):dash.cell(idx,1,code)
dv=DataValidation(type='list',formula1='$A$18:$A$45');dash.add_data_validation(dv);dv.add(dash['B4'])
dash.column_dimensions['A'].width=43;dash.column_dimensions['B'].width=65;dash.column_dimensions['D'].width=18
for r in (1,6,13):
 for c in dash[r][:2]:c.fill=PatternFill('solid',fgColor=navy);c.font=Font(color='FFFFFF',bold=True,size=13 if r==1 else 11)
for r in range(7,12):dash[f'B{r}'].font=Font(bold=True,size=16,color=teal)
dash['B4'].fill=PatternFill('solid',fgColor='D9F4F2');dash['B4'].font=Font(bold=True,color=navy)
for r in (8,9):dash[f'B{r}'].number_format='#,##0.00'
dash['B10'].number_format='0.00';dash.sheet_view.showGridLines=False
for ws,title,anchor,maxrow,xcol,ycol in [(mon,'Importe mensual','D3',min(len(monthly)+1,35),1,2),(reg,'Pedidos por estado','H3',28,1,2),(cat,'Top categorías','H3',11,1,2)]:
 ch=LineChart() if ws==mon else BarChart();ch.title=title;ch.width=18;ch.height=9
 ch.add_data(Reference(ws,min_col=ycol,min_row=1,max_row=maxrow),titles_from_data=True)
 ch.set_categories(Reference(ws,min_col=xcol,min_row=2,max_row=maxrow));ws.add_chart(ch,anchor)
for label,url in [('Olist Kaggle','https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce'),('IBGE 2017','https://ftp.ibge.gov.br/Estimativas_de_Populacao/Estimativas_2017/')]:src.append([label,url])
src.column_dimensions['A'].width=23;src.column_dimensions['B'].width=95
out=ROOT/'Dashboard_y_Datos_Olist_IBGE.xlsx';w.save(out)
# PDF
styles=getSampleStyleSheet();styles.add(ParagraphStyle(name='CoverCustom',parent=styles['Title'],fontSize=22,leading=27,textColor=colors.HexColor('#17324D'),spaceAfter=22))
styles.add(ParagraphStyle(name='BodyCustom',parent=styles['BodyText'],fontSize=10.2,leading=15,spaceAfter=9))
styles['Heading1'].textColor=colors.HexColor('#087E8B')
story=[]
def p(text):story.append(Paragraph(text,styles['BodyCustom']))
def h(text):story.append(Paragraph(text,styles['Heading1']))
def pic(name):story.append(Image(str(ROOT/'graficos'/name),width=16*cm,height=8.2*cm));story.append(Spacer(1,9))
story.append(Spacer(1,4*cm));story.append(Paragraph('ANÁLISIS EXPLORATORIO DE DATOS',styles['CoverCustom']))
p('Comercio electrónico brasileño: ventas, logística, satisfacción y contexto demográfico')
p('Proyecto EDA · Python, Pandas y dashboard operativo en Excel')
p('Cristina Moreno Aragón | Diciembre de 2026')
p('Fuentes: Olist (Kaggle), datos de pedidos 2016–2018; IBGE, población estimada de 2017.')
story.append(PageBreak())
h('1. Objetivos y alcance')
p('Analizar patrones de compra, distribución geográfica, importes de artículos, entregas y valoraciones, incorporando la población estatal de 2017. El análisis es observacional y no permite atribuir causalidad.')
p(f'El conjunto final contiene <b>{len(D):,} filas y {len(D.columns)} columnas</b>, a nivel de artículo de pedido; se identifican <b>{D.order_id.nunique():,} pedidos distintos</b>. Para evitar duplicar pedidos, las métricas de pedidos se calculan en una tabla agregada por order_id.')
h('2. Origen de datos y relaciones')
p('Fuente A: cinco CSV originales de Olist (clientes, pedidos, artículos, productos y valoraciones). Fuente B: Excel oficial IBGE de población por estado en 2017. Relaciones: artículos → pedidos (order_id); pedidos → clientes (customer_id); artículos → productos (product_id); pedidos → una valoración por pedido (order_id); clientes → población estatal (customer_state).')
p('La unión con IBGE es muchos-a-uno y se realiza mediante las 27 abreviaturas oficiales de los estados. Las valoraciones duplicadas se reducen a una por pedido, conservando la primera fecha registrada. Las cifras monetarias se expresan en reales brasileños (R$).')
h('3. Calidad, limpieza y transformación')
for _,row in quality.iterrows():p(f"<b>{row.indicador}:</b> {row.valor:,}.")
p('Se convierten fechas a tipo fecha/hora; se detectan importes negativos y plazos de entrega negativos; se conservan nulos sin imputación arbitraria; se crean importe de artículo más envío, retraso respecto a fecha estimada, plazo de entrega, mes, volumen, peso y otras variables. Para análisis de importe se utilizan artículos de pedidos entregados con importe y plazo válidos.')
h('4. Análisis descriptivo')
p(f'Pedidos entregados: <b>{len(valid):,}</b>. Importe total de artículos y envío de pedidos entregados: <b>R$ {valid.importe.sum():,.2f}</b>. Ticket medio por pedido entregado: <b>R$ {valid.importe.mean():,.2f}</b>; mediana: <b>R$ {valid.importe.median():,.2f}</b>. Valoración media en pedidos entregados con reseña: <b>{valid.review.mean():.2f}/5</b>.')
p(f'Categoría con mayor importe analizable: <b>{cats.iloc[0].categoria}</b>. Estado con mayor número de pedidos entregados: <b>{regions.sort_values("pedidos",ascending=False).iloc[0].estado}</b>.')
p('Las ventas mensuales se representan como suma de importes de artículos entregados según el mes de compra. No se interpretan como beneficio neto, ya que no existen costes operativos suficientes.')
pic('01_ventas_mensuales.png');pic('02_top_categorias.png')
h('5. Análisis estadístico e hipótesis')
p(f'H1: asociación entre importe del pedido y valoración (Spearman): rho = <b>{r_price:.3f}</b>, p = <b>{p_price:.3g}</b>, n = {len(v):,}. La prueba evalúa asociación monotónica, no causalidad.')
p(f'H2: diferencia de valoración entre entregas tardías y puntuales (Mann-Whitney): U = <b>{u:,.0f}</b>, p = <b>{p_late:.3g}</b>, n tardías = {len(a):,}, n puntuales = {len(b):,}. Medianas respectivas: {a.median():.1f} y {b.median():.1f}.')
p(f'H3: asociación entre población estatal y número de pedidos entregados (Spearman): rho = <b>{r_pop:.3f}</b>, p = <b>{p_pop:.3g}</b>, n = {len(regions)} estados. La base Olist no es una muestra representativa del comercio brasileño.')
p('Los contrastes son exploratorios. Las múltiples observaciones por cliente y las diferencias regionales pueden afectar a la independencia estadística. Los resultados no prueban que un retraso provoque una mala valoración.')
pic('04_valoracion_retraso.png');pic('05_poblacion_pedidos.png')
h('6. Visualización y dashboard operativo')
p('El Excel adjunto contiene un dashboard con selector de estado, indicadores calculados y tablas con gráficos de ventas mensuales, pedidos por estado y categorías. El filtro del dashboard actualiza las tarjetas por estado; los gráficos de las hojas auxiliares muestran la visión global. Incluye datos unificados, estadísticas, controles de calidad y fuentes.')
pic('03_estados.png');pic('06_importe_pedidos.png')
h('7. Conclusiones y decisiones de negocio')
p(f'El volumen de pedidos se concentra especialmente en {regions.sort_values("pedidos",ascending=False).iloc[0].estado}; las diferencias regionales deben leerse junto con población y cobertura comercial. La categoría {cats.iloc[0].categoria} concentra el mayor importe registrado entre artículos entregados.')
p(f'Las valoraciones medianas de entregas tardías y puntuales fueron {a.median():.1f} y {b.median():.1f}, respectivamente. Esta diferencia justifica supervisar puntualidad y satisfacción conjuntamente, sin atribuir efectos causales.')
p('Se recomienda monitorizar: ticket medio por pedido, proporción de entregas tardías, puntuación media y distribución geográfica. Para análisis de rentabilidad se necesitarían costes de adquisición, marketing, devoluciones y operación.')
h('8. Limitaciones y reproducibilidad')
p('Los datos son históricos (2016–2018) y la población corresponde a 2017. El importe por artículo no equivale a margen ni beneficio. El fichero de artículos puede incluir varios artículos por pedido; las valoraciones se asignan al pedido, no necesariamente a cada producto. La selección de una reseña por pedido es una regla documentada. Los nulos de fechas de entrega impiden clasificar algunas entregas. Los datos originales se conservan intactos.')
p('El repositorio incluye los seis archivos originales, el código Python, el CSV unificado, las pruebas estadísticas, los gráficos, el dashboard Excel y este informe. Se pueden repetir las transformaciones ejecutando el script en Visual Studio Code.')
h('9. Fuentes')
p('Olist, Brazilian E-Commerce Public Dataset: https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce')
p('IBGE, Estimativas de População 2017: https://ftp.ibge.gov.br/Estimativas_de_Populacao/Estimativas_2017/')
p('Los gráficos son visualizaciones estadísticas generadas con Python a partir de los datos originales, no imágenes sintéticas.')
pdf=ROOT/'Informe_EDA_Olist_IBGE.pdf'
SimpleDocTemplate(str(pdf),pagesize=(21*cm,29.7*cm),rightMargin=2.2*cm,leftMargin=2.2*cm,topMargin=1.8*cm,bottomMargin=1.8*cm).build(story)
readme=f'''# Proyecto EDA completo: Olist + IBGE

Autora: Cristina Moreno Aragón

## Entregables
- `datos_originales/`: seis archivos sin modificar de dos fuentes independientes (cinco Olist y uno IBGE).
- `datos_procesados/olist_ibge_unificado.csv`: **{len(D):,} filas x {len(D.columns)} columnas**.
- `Dashboard_y_Datos_Olist_IBGE.xlsx`: dashboard con selector de estado, datos y gráficos.
- `Informe_EDA_Olist_IBGE.pdf`: memoria completa con resultados reales.
- `graficos/`: seis visualizaciones.
- `datos_procesados/`: tablas de calidad, resultados estadísticos, ventas por mes, estados y categorías.
- `codigo/analisis_eda.py`: script reproducible de generación de resultados.

## Fuentes
- Olist: https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce
- IBGE: https://ftp.ibge.gov.br/Estimativas_de_Populacao/Estimativas_2017/

## Requisitos del curso
- Python, Pandas, VS Code: código reproducible.
- Dos fuentes: Kaggle Olist e IBGE.
- Más de 50.000 filas y 20 columnas: sí.
- Limpieza, estadística, visualización, dashboard e informe: incluidos.

## Reproducción
En VS Code abrir esta carpeta y ejecutar:

`python -m pip install -r requirements.txt`

`python codigo/analisis_eda.py`

La ejecución regenera el CSV unificado y las tablas analíticas, los gráficos, el dashboard y el informe. Los datos originales no se alteran.

## Notas metodológicas
- Una fila del conjunto final es un **artículo de pedido**. No sumar `order_id` como si fuera un pedido distinto.
- Para métricas de pedidos usar la tabla `pedidos_agregados.csv`.
- Una valoración por pedido (primera registrada) evita duplicar ventas.
- IBGE es una tabla de población estatal de 2017; no permite afirmar representatividad comercial.
- El dashboard Excel permite filtrar tarjetas por estado; gráficos auxiliares muestran datos globales.
- No se incluyen datos inventados.
'''
(ROOT/'README.md').write_text(readme,encoding='utf-8')
(ROOT/'requirements.txt').write_text('pandas>=2.0\nnumpy>=1.24\nscipy>=1.10\nmatplotlib>=3.7\nopenpyxl>=3.1\nxlrd>=2.0\nreportlab>=4.0\n',encoding='utf-8')
# copy this script as reproducible entrypoint, change ROOT path and input location
script=Path(__file__).read_text(encoding='utf-8')
script=script.replace("ROOT=Path(__file__).resolve().parent.parent;ROOT.mkdir(exist_ok=True)","ROOT=Path(__file__).resolve().parent.parent;ROOT.mkdir(exist_ok=True)")
script=script.replace("for f in files:
    assert (ROOT/'datos_originales'/f).exists(), f'Falta archivo original: {f}'","for f in files:\n    assert (ROOT/'datos_originales'/f).exists(), f'Falta archivo original: {f}'")
(ROOT/'codigo'/'analisis_eda.py').write_text(script,encoding='utf-8')
print('FINAL',len(D),len(D.columns),'orders',len(valid),'PDF',pdf.stat().st_size,'XLSX',out.stat().st_size)
with zipfile.ZipFile('/mnt/data/Proyecto_EDA_Completo_Olist_IBGE.zip','w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as z:
 for f in ROOT.rglob('*'):
  if f.is_file():z.write(f,f.relative_to(ROOT.parent))
print('ZIP',os.path.getsize('/mnt/data/Proyecto_EDA_Completo_Olist_IBGE.zip'))
