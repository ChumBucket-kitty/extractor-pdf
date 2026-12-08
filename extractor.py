import io, re, unicodedata
from decimal import Decimal, InvalidOperation
import fitz
import pdfplumber
import pandas as pd

COLS = ['Archivo','Página','Formato','Moneda','Código','ISBN','Código de barras','Código interno','Descripción','Editorial','Cantidad','Unidad','Clave SAT','Clave unidad','Precio unitario','Descuento %','Descuento importe','Importe','Impuesto','Neto calculado','Método','Alertas']
NUM = r'[\d,]+(?:\.\d+)?'
CODE = r'(?:\d[\d-]{8,16}[\dXx])'

def clean(s):
    return ' '.join(str(s or '').split())

def norm(s):
    return re.sub(r'[^a-z0-9% ]','',unicodedata.normalize('NFKD',clean(s)).encode('ascii','ignore').decode().lower()).strip()

def number(s):
    s=clean(s).replace('$','').replace('%','').replace(' ','').replace(',','')
    try:
        return float(Decimal(s)) if s else None
    except InvalidOperation: return None

def code(s):
    return re.sub(r'[\s-]','',clean(s))

def valid_isbn(s):
    if re.fullmatch(r'97[89]\d{10}',s):
        return sum(int(x)*(1 if i%2==0 else 3) for i,x in enumerate(s))%10==0
    if re.fullmatch(r'\d{9}[\dXx]',s):
        return sum((10-i)*(10 if x.upper()=='X' else int(x)) for i,x in enumerate(s))%11==0
    return False

def build(**kw):
    d={k:None for k in COLS}; d.update(kw)
    c=code(d['Código']); d['Código']=c or None
    if c.startswith(('978','979')) or re.fullmatch(r'\d{9}[\dXx]',c):
        d['ISBN']=c
    elif re.fullmatch(r'\d{13}',c) and not d['Código de barras']:
        d['Código de barras']=c
    flags=[]
    if not c: flags.append('Sin código')
    if d['ISBN'] and not valid_isbn(d['ISBN']): flags.append('ISBN no supera dígito de control')
    if not d['Descripción']: flags.append('Sin descripción')
    if d['Cantidad'] is None: flags.append('Sin cantidad')
    q,p,i,disc=(d[k] for k in ['Cantidad','Precio unitario','Importe','Descuento importe'])
    if q is not None and p is not None and i is not None and abs(q*p-i)>0.02:
        flags.append('Cantidad × precio no coincide con importe; revisar criterio del documento')
    if i is not None and disc is not None:
        d['Neto calculado']=round(i-disc+(d['Impuesto'] or 0),2)
    if d['Método']=='OCR': flags.append('OCR: verificar contra original')
    d['Alertas']='; '.join(flags)
    return d

ALIASES={
 'Cantidad':['cantidad','cant','qty','quantity','un','uds','unidades','piezas'],
 'Código':['codigo','producto','isbn','isbn13','isbn10','sku','ean','material','no identificacion','numero de identificacion','item code','part number','codigo de producto'],
 'Código de barras':['cbarras','codigo de barras','barcode','ean13','gtin'],
 'Código interno':['cproveedor','codigo proveedor','codigo interno','id'],
 'Descripción':['descripcion','titulo','descripcion del bien yo servicio','description','title','concepto','nombre','articulo'],
 'Editorial':['editorial','marca','publisher'],
 'Precio unitario':['precio unitario','costo unitario','valor unitario','unit price','precio','price'],
 'Importe':['importe','total','amount','importe total','subtotal','precio total','line total'],
 'Descuento %':['% desc','% descuento','descuento %','desc %','discount %'],
 'Descuento importe':['descuento','discount','importe descuento'],
 'Unidad':['unidad','unit','unidad de medida'],
 'Impuesto':['iva','impuesto','tax'],
}

def table_rows(t):
    for n,h in enumerate(t[:4]):
        mapping={};
        for j,v in enumerate(h):
            s=norm(v)
            key=next((k for k,vals in ALIASES.items() if s in vals),None)
            if key=='Precio unitario' and key in mapping.values() and s=='precio': key='Importe'
            if key and key not in mapping.values(): mapping[j]=key
        if {'Cantidad','Descripción'} <= set(mapping.values()) and set(mapping.values()) & {'Código','Código de barras'}:
            if h and not clean(h[0]) and 0 not in mapping: mapping[0]='Código interno'
            out=[]
            for r in t[n+1:]:
                d={k:clean(r[j]) if j<len(r) else '' for j,k in mapping.items()}
                c=d.get('Código') or d.get('Código de barras') or ''
                if not c or norm(c) in ['total','subtotal','codigo','isbn','producto'] or not d.get('Descripción'): continue
                q=number(d.get('Cantidad'))
                if q is None: continue
                d['Código']=c
                for k in ['Cantidad','Precio unitario','Importe','Descuento %','Descuento importe','Impuesto']:
                    if k in d: d[k]=number(d[k])
                out.append(d)
            return out
    return []

CFDI=re.compile(r'^\s*('+NUM+r')\s+(\d{8})\s+(.*?)\s+([A-Z]\d{2})\s+(.+?)\s+\$('+NUM+r')\s+\$('+NUM+r')\s+\$('+NUM+r')\s+('+NUM+r')%\s*$')

def cfdi_rows(text):
    rows=[]; pending=None
    for l in text.splitlines():
        l=l.strip(); m=CFDI.match(l)
        if m:
            q,sat,u,cu,desc,p,i,d,pc=m.groups()
            pending={'Cantidad':number(q),'Clave SAT':sat,'Unidad':u,'Clave unidad':cu,'Descripción':desc,'Precio unitario':number(p),'Importe':number(i),'Descuento importe':number(d),'Descuento %':number(pc)}
        elif pending is not None and re.search(r'N[uú]mero de identificaci[oó]n:',l,re.I):
            pending['Código']=l.split(':',1)[-1].strip(); rows.append(pending); pending=None
        elif pending is not None and l:
            pending['Descripción']+=' '+l
        elif rows and l.startswith('TRASLADO:'):
            tax=re.search(r'Importe:\s*\$('+NUM+r')',l)
            if tax: rows[-1]['Impuesto']=number(tax[1])
    return rows

def simple_rows(text,fmt):
    rows=[]
    for l in text.splitlines():
        l=l.strip()
        if fmt=='Vanjupe':
            m=re.match(r'^(\d+)\s+('+CODE+r')\s+('+CODE+r')\s+(.*)$',l)
            if m:
                q,c,b,tail=m.groups(); tail=re.sub(r'^null\s+','',tail); parts=re.split(r'\s{2,}',tail)
                rows.append({'Cantidad':number(q),'Código':c,'Código de barras':code(b),'Descripción':parts[0],'Editorial':parts[-1] if len(parts)>1 else None})
        elif fmt=='Books2Go':
            m=re.match(r'^(\d+)\s+('+CODE+r')\s+(.+?)\s+('+NUM+r')\s+('+NUM+r')\s+('+NUM+r')$',l)
            if m:
                q,c,t,d,p,i=m.groups(); rows.append({'Cantidad':number(q),'Código':c,'Descripción':t,'Descuento %':number(d),'Precio unitario':number(p),'Importe':number(i)})
        else:
            # General fallback: quantity + code + description + optional price columns.
            m=re.match(r'^(\d+(?:\.\d+)?)\s+('+CODE+r')\s+(.+)$',l)
            if m:
                q,c,t=m.groups(); parts=re.split(r'\s{2,}',t); d={'Cantidad':number(q),'Código':c,'Descripción':parts[0]}
                # Do not assign unlabeled monetary columns; preserve them in raw text.
                rows.append(d)
    return rows

def extract(data,name,ocr='auto',lang='spa+eng'):
    rows=[]; logs=[]; raw=[]
    with fitz.open(stream=data,filetype='pdf') as doc, pdfplumber.open(io.BytesIO(data)) as pl:
        first=doc[0].get_text(sort=True); n=norm(first)
        fmt='CFDI Porrúa' if 'numero de identificacion' in n and 'clave prod' in n else 'Buscalibre' if 'orden de reposicion' in n else 'Vanjupe' if 'isbn13' in n and 'cbarras' in n else 'Books2Go' if 'books 2 go' in n else 'Tabla general'
        mm=re.search(r'Moneda:\s*([A-Z]{3})\b',first); currency=mm[1] if mm else None
        for i,page in enumerate(doc):
            text=page.get_text(sort=True); method='Texto'; notes=[]; found=[]
            if ocr=='always' or (ocr=='auto' and len(text.strip())<40):
                try:
                    tp=page.get_textpage_ocr(language=lang,dpi=300,full=True); text=page.get_text(sort=True,textpage=tp); method='OCR'
                except Exception as e: notes.append('OCR no disponible: '+str(e))
            if fmt=='CFDI Porrúa' or ('Número de identificación:' in text and 'Clave prod.' in text):
                found=cfdi_rows(text)
                expected=len(re.findall(r'N[uú]mero de identificaci[oó]n:',text,re.I))
                if expected!=len(found): notes.append(f'Identificadores: {expected}; partidas: {len(found)}')
                if not found and expected==0: notes.append('Página sin conceptos identificados')
            elif fmt in ['Vanjupe','Books2Go']:
                found=simple_rows(text,fmt)
            else:
                if method!='OCR':
                    try:
                        for t in pl.pages[i].extract_tables(): found.extend(table_rows(t))
                        if found: method='Tabla geométrica'
                    except Exception as e: notes.append('Error al detectar tabla: '+str(e))
                if not found:
                    found=simple_rows(text,fmt); notes.append('Formato no reconocido por tabla; revisar columnas y filas omitidas')
            if not found and not notes: notes.append('No se detectaron partidas; revisar página')
            for d in found:
                r=build(**{'Archivo':name,'Página':i+1,'Formato':fmt,'Moneda':currency,'Método':method,**d})
                if fmt=='Tabla general' and method!='Tabla geométrica': r['Alertas']='; '.join(filter(None,[r['Alertas'],'Extracción aproximada; revisar columnas']))
                rows.append(r)
            logs.append({'Archivo':name,'Página':i+1,'Partidas':len(found),'Método':method,'Observación':'; '.join(notes)})
            raw.append({'Archivo':name,'Página':i+1,'Texto':text})
    return pd.DataFrame(rows,columns=COLS),pd.DataFrame(logs),pd.DataFrame(raw)
