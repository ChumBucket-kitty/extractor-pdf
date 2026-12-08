import io
import hashlib
import pandas as pd
import streamlit as st
import fitz
from extractor import extract, COLS
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title='PDF → Excel | Materiales', page_icon='📄', layout='wide')


def excel_bytes(items, logs, raw):
    stream=io.BytesIO()
    with pd.ExcelWriter(stream,engine='openpyxl') as w:
        items.to_excel(w,sheet_name='Materiales',index=False)
        logs.to_excel(w,sheet_name='Control de páginas',index=False)
        # Excel has a 32,767 character cell limit. Split long pages without losing text.
        chunks=[]
        for r in raw.to_dict('records'):
            t=r['Texto']; chunks.extend({'Archivo':r['Archivo'],'Página':r['Página'],'Fragmento':j//30000+1,'Texto':t[j:j+30000]} for j in range(0,max(1,len(t)),30000))
        pd.DataFrame(chunks,columns=['Archivo','Página','Fragmento','Texto']).to_excel(w,sheet_name='Texto original',index=False)
        for ws in w.book.worksheets:
            ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
            for c in ws[1]:
                c.fill=PatternFill('solid',fgColor='25364B'); c.font=Font(color='FFFFFF',bold=True)
            for col in ws.columns:
                name=col[0].value; idx=col[0].column
                ws.column_dimensions[get_column_letter(idx)].width= min(75,max(14,len(str(name))+3, max((len(str(c.value or '')) for c in list(col)[1:100]),default=0)+2))
                for c in list(col)[1:]:
                    if isinstance(c.value,str): c.data_type='s' # Never interpret extracted text as a formula.
                    if name in ('Código','ISBN','Código interno','Código de barras','Clave SAT','Clave unidad'): c.number_format='@'
                    elif name in ('Precio unitario','Importe','Descuento importe','Neto calculado','Impuesto','Descuento %'): c.number_format='#,##0.00'
                    if name=='Alertas' and c.value: c.fill=PatternFill('solid',fgColor='FFF1C2')
    return stream.getvalue()

st.title('PDF → Excel')
st.caption('Extractor de materiales · Facturas, órdenes de compra y reposiciones')
with st.sidebar:
    st.header('Configuración')
    ocr=st.selectbox('Reconocimiento OCR',['Automático','Desactivado','Forzar OCR'])
    lang=st.text_input('Idiomas OCR','spa+eng',help='Requiere Tesseract y sus modelos instalados.')
    st.info('Los PDF se procesan en el servidor que ejecuta la aplicación. Si usas Streamlit Cloud, evita cargar documentos confidenciales sin autorización. No se utilizan API de extracción externas.')
files=st.file_uploader('Selecciona documentos PDF',type=['pdf'],accept_multiple_files=True)
if not files:
    st.info('Carga uno o varios documentos para comenzar. No se agrupan códigos repetidos automáticamente.')
    st.stop()
blobs=[(f.name,f.getvalue()) for f in files]
key=tuple((n,hashlib.sha256(b).hexdigest()) for n,b in blobs)
if st.button('Extraer materiales',type='primary'):
    ds=[]; ls=[]; rs=[]; progress=st.progress(0,text='Procesando archivos…')
    for i,(name,data) in enumerate(blobs):
        try:
            d,l,r=extract(data,name,{'Automático':'auto','Desactivado':'off','Forzar OCR':'always'}[ocr],lang)
            ds.append(d); ls.append(l); rs.append(r)
        except Exception as e:
            ls.append(pd.DataFrame([{'Archivo':name,'Página':None,'Partidas':0,'Método':'Error','Observación':str(e)}]))
        progress.progress((i+1)/len(blobs),text=f'{i+1} de {len(blobs)} documentos')
    st.session_state['result']=(key,pd.concat(ds,ignore_index=True) if ds else pd.DataFrame(columns=COLS),pd.concat(ls,ignore_index=True),pd.concat(rs,ignore_index=True) if rs else pd.DataFrame(columns=['Archivo','Página','Texto']))
    st.session_state['run_id']=st.session_state.get('run_id',0)+1
    progress.empty()
result=st.session_state.get('result')
if not result or result[0]!=key: st.stop()
_,items,logs,raw=result
m1,m2,m3,m4=st.columns(4)
m1.metric('Documentos',len(blobs)); m2.metric('Partidas detectadas',len(items)); m3.metric('Piezas detectadas',f'{pd.to_numeric(items.Cantidad,errors="coerce").sum():,.2f}'.rstrip('0').rstrip('.')); m4.metric('Partidas con alertas',int(items.Alertas.fillna('').ne('').sum()))
t1,t2,t3=st.tabs(['Materiales','Control y revisión','Documento original'])
with t1:
    st.caption('Edita las celdas o añade las partidas omitidas. Los importes y las alertas provienen de la extracción inicial; revisa los cálculos después de editar.')
    config={c:st.column_config.TextColumn(c) for c in ['Código','ISBN','Código de barras','Código interno','Clave SAT','Clave unidad']}
    editable=items.copy()
    for c in ['Cantidad','Precio unitario','Descuento %','Descuento importe','Importe','Impuesto','Neto calculado']:
        editable[c]=pd.to_numeric(editable[c],errors='coerce').astype(float)
    for c in set(COLS)-{'Página','Cantidad','Precio unitario','Descuento %','Descuento importe','Importe','Impuesto','Neto calculado'}:
        editable[c]=editable[c].astype('string')
    editable['Página']=pd.to_numeric(editable['Página'],errors='coerce').astype('Int64')
    edited=st.data_editor(editable,hide_index=True,use_container_width=True,num_rows='dynamic',column_config=config,key=f'editor_{st.session_state.run_id}')
    st.download_button('Descargar Excel (.xlsx)',excel_bytes(edited,logs,raw),'materiales_extraidos.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',type='primary')
with t2:
    st.subheader('Control de extracción por página')
    st.dataframe(logs,hide_index=True,use_container_width=True)
    st.subheader('Partidas con observaciones')
    st.dataframe(edited[edited.Alertas.fillna('').ne('')],hide_index=True,use_container_width=True)
    st.subheader('Importes por documento y moneda')
    if len(edited):
        grp=edited.groupby(['Archivo','Moneda'],dropna=False)
        summary=grp[['Cantidad','Importe','Descuento importe','Neto calculado']].sum(min_count=1).reset_index()
        summary['Partidas']=grp.size().values
        st.dataframe(summary,hide_index=True,use_container_width=True)
    st.warning('Las páginas sin partidas o con OCR requieren revisión. El programa no garantiza detectar todas las filas en formatos desconocidos.')
with t3:
    idx=st.selectbox('Archivo',range(len(blobs)),format_func=lambda x:blobs[x][0])
    name,data=blobs[idx]
    try:
        with fitz.open(stream=data,filetype='pdf') as doc:
            pn=st.number_input('Página',min_value=1,max_value=len(doc),value=1,key=f'page_{idx}_{hashlib.sha256(data).hexdigest()[:12]}')
            a,b=st.columns(2)
            with a: st.image(doc[int(pn)-1].get_pixmap(matrix=fitz.Matrix(1.5,1.5)).tobytes('png'),use_container_width=True)
            with b:
                matches=raw[(raw.Archivo==name)&(raw.Página==pn)]
                st.text_area('Texto recuperado',matches.iloc[0].Texto if len(matches) else '',height=650,key=f'raw_{idx}_{pn}_{st.session_state.run_id}')
    except Exception as e: st.error(str(e))
