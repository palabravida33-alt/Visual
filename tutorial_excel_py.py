"""Conciliación local Santander / D2-16. Python 3.10+; pip install openpyxl.
No modifica fuentes. No envía información. Salida borrador para revisión.
"""
from pathlib import Path
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from collections import defaultdict, Counter
import re, unicodedata, sys
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel

# Opcional: configurar rutas aquí para no escribirlas cada vez.
RUTA_SANTANDER = r""
ARCHIVO_D216 = r""
# fecha_suscripcion del D2-16 versus fecha trade (no fecha inicio) del swap.
FECHA_SWAP = 'TRADE'  # cambiar a 'INICIO' solo si se confirma esa equivalencia
CONTRAPARTES = {'SNT', 'SANTANDER', 'BANCO SANTANDER CHILE'}
CENT = Decimal('0.01')


def norm(x):
    return ' '.join(''.join(c for c in unicodedata.normalize('NFKD', str(x or '')) if not unicodedata.combining(c)).upper().replace('_',' ').split())


def num(x):
    if x is None or isinstance(x, bool): return None
    if isinstance(x, (int,float,Decimal)):
        try:
            v = Decimal(str(x)); return v if v.is_finite() else None
        except InvalidOperation: return None
    s = str(x).strip().replace('\u00a0','').replace(' ','').replace('$','')
    if s.startswith('(') and s.endswith(')'): s = '-' + s[1:-1]
    # Textos con coma decimal, habituales en los reportes chilenos.
    if ',' in s: s = s.replace('.','').replace(',','.')
    elif re.fullmatch(r'[+-]?\d{1,3}(\.\d{3})+',s): s = s.replace('.','')
    try:
        v = Decimal(s); return v if v.is_finite() else None
    except InvalidOperation: return None


def rounded(v): return v.quantize(CENT, rounding=ROUND_HALF_UP) if v is not None else None


def day(x, epoch=None):
    if isinstance(x, datetime): return x.date()
    if isinstance(x, date): return x
    if epoch is not None and isinstance(x,(int,float)) and 20000 < x < 80000:
        d = from_excel(x,epoch); return d.date() if isinstance(d,datetime) else None
    for fmt in ('%Y-%m-%d','%d-%m-%Y','%d/%m/%Y','%Y/%m/%d','%Y%m%d','%Y-%m-%d %H:%M:%S'):
        try: return datetime.strptime(str(x).strip(),fmt).date()
        except (ValueError,TypeError): pass
    return None


def fixed(q,r):
    vals=[]
    for v in (q,r):
        m=re.search(r'FIJANO\s*([+-])\s*(\d+(?:[,.]\d+)?)',str(v or ''),re.I)
        if m:
            n=Decimal(m.group(2).replace(',','.')); vals.append(n if m.group(1)=='+' else -n)
    return vals[0] if len(vals)==1 else None


def find_col(headers, *aliases):
    for a in aliases:
        a=norm(a)
        if a in headers: return headers.index(a)
    return None


def get(row,i): return row[i] if i is not None and i < len(row) else None


def path_input(label, default=''):
    return Path((input(f'{label} [{default}]: ').strip() or default).strip('"')).expanduser()


def files_for(folder,kind):
    return sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in ('.xlsx','.xlsm','.xls') and not p.name.startswith('~$') and 'MTM' in norm(p.stem) and kind in norm(p.stem) and 'REPORTE' in norm(p.stem))


def report(path, kind, d):
    if path.suffix.lower()=='.xls': raise ValueError('Formato .xls: guardar copia como .xlsx antes de ejecutar')
    book=load_workbook(path,read_only=True,data_only=True)
    results=[]; warnings=[]
    try:
        for ws in book.worksheets:
            fund=None; cols=None
            for n,row in enumerate(ws.iter_rows(values_only=True),1):
                labels=[norm(x) for x in row]
                for label in labels:
                    m=re.search(r'\bFONDO\s+(?:TIPO\s+)?([A-E])\b',label)
                    if m: fund=m.group(1); break
                mtm=find_col(labels,'MTM NETO CLP','MTM NETO (CLP)','MTM NETO EN CLP')
                nom=find_col(labels,'NOMINAL')
                if mtm is not None and nom is not None:
                    cols={'mtm':mtm,'nom':nom,
                          'id':find_col(labels,'NUMERO OPERACION','N° OPERACION','N° MDR','Nº MDR','N MDR','N° NDR','Nº NDR','N NDR','N° M DR'),
                          'trade':find_col(labels,'FECHA TRADE','FEC TRADE','FECHA OPERACION'),
                          'start':find_col(labels,'FECHA INICIO','FEC INICIO','FEC. INICIO'),
                          'maturity':find_col(labels,'FECHA VENCIMIENTO','FEC VENCIMIENTO','FEC. VENCIMIENTO'),
                          'price':find_col(labels,'PRECIO EJERCICIO'),
                          'active_type':find_col(labels,'TIPO TASA ACTIVA'),
                          'passive_type':find_col(labels,'TIPO TASA PASIVA'),
                          'active':find_col(labels,'TASA ACTIVA'),
                          'passive':find_col(labels,'TASA PASIVA')}
                    continue
                if cols is None: continue
                nominal=num(get(row,cols['nom'])); mtm_value=num(get(row,cols['mtm']))
                start=day(get(row,cols['start']),book.epoch); trade=day(get(row,cols['trade']),book.epoch)
                maturity=day(get(row,cols['maturity']),book.epoch)
                if nominal is None or (start is None and trade is None and maturity is None): continue
                rid=get(row,cols['id'])
                if kind=='SWAP':
                    rates=[num(get(row,cols[leg])) for leg in ('active','passive') if norm(get(row,cols[leg+'_type'])) in ('FIXED','FIJA','FIJO','FIJANO')]
                    value=rates[0] if len(rates)==1 else None
                    sub=trade if FECHA_SWAP=='TRADE' else start
                else:
                    value=num(get(row,cols['price'])); sub=start
                if None in (fund,sub,value,mtm_value) or nominal==0:
                    warnings.append([d,kind,str(path),ws.title,n,'Fila sin fondo, fecha, nominal, tasa/precio o MTM válido']); continue
                results.append(dict(date=d,fund=fund,kind=kind,sub=sub,nom=abs(nominal),value=rounded(value),raw_value=value,mtm=mtm_value,id=str(rid or ''),file=str(path),sheet=ws.title,row=n,maturity=maturity))
    finally: book.close()
    if not results: warnings.append([d,kind,str(path),'',None,'Sin operaciones reconocidas: revisar encabezados o fórmulas sin valor guardado'])
    return results,warnings


def key(rec): return tuple(rec[x] for x in ('date','fund','kind','sub','nom','value'))


def locate_d2(wb):
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1,max_row=min(30,ws.max_row)):
            h=[norm(c.value) for c in row]
            if len(h)>=18 and h[0]=='FECHA INFORME' and h[1]=='FONDO' and h[9]=='UNIDAD' and 'VALORIZACION CONTRAPAR' in h[15] and 'TASA PACTADA' in h[16] and 'TASA PACTADA' in h[17]:
                return ws,row[0].row
    raise ValueError('No se reconoce el D2-16 (A fecha_informe, B fondo, J unidad, P valorizacion_contraparte, Q/R tasas). No se modificó nada.')


def d2_records(wb, selected):
    ws,header=locate_d2(wb); records=[]
    for n in range(header+1,ws.max_row+1):
        v=[ws.cell(n,c).value for c in range(1,19)]
        d=day(v[0],wb.epoch)
        if d not in selected or norm(v[5]) not in CONTRAPARTES: continue
        rate=fixed(v[16],v[17]); price=num(v[7]); kind='SWAP' if rate is not None else 'FORWARD' if price is not None and price>0 and not any('FIJANO' in norm(t) for t in v[16:18]) else None
        value=rate if kind=='SWAP' else price if kind=='FORWARD' else None
        fund=norm(v[1]); nominal=num(v[9]); sub=day(v[8],wb.epoch)
        records.append(dict(date=d,fund=fund,kind=kind,sub=sub,nom=abs(nominal) if nominal is not None else None,value=rounded(value),raw_value=value,id=str(v[6] or ''),row=n,ccy=norm(v[11]),fx=num(v[12]),old=v[15],admin=num(v[14]),sp=num(v[13])))
    return ws,records


def converted(bank, target, allow_fx):
    clp=-bank['mtm']
    if target['ccy'] in ('CLP','PESO','PESOS','$'): return clp
    if allow_fx and target['ccy'] in ('USD','US$','US DOLLAR','DOLAR','DOLARES') and target['fx'] is not None and target['fx']>0:
        return clp/target['fx']
    return None


def add_sheet(wb,name,headers,rows):
    base=name; i=2
    while name in wb.sheetnames: name=f'{base}_{i}'; i+=1
    ws=wb.create_sheet(name); ws.append(headers)
    for row in rows:
        ws.append([float(x) if isinstance(x,Decimal) else x for x in row])
    for cell in ws[1]:
        cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='254B62')
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
    for col in ws.columns:
        width=max(len(str(c.value or '')) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width=min(75,max(14,width+2))
        for c in col[1:]:
            if isinstance(c.value,date): c.number_format='yyyy-mm-dd'
            elif isinstance(c.value,float): c.number_format='#,##0.00'
    return ws


def main():
    print('\nCONCILIACIÓN SANTANDER / D2-16 — borrador local\n')
    root=path_input('Ruta de la carpeta Santander',RUTA_SANTANDER)
    if not root.is_dir(): raise ValueError('Ruta Santander inválida')
    paths=defaultdict(list)
    for p in root.iterdir():
        if p.is_dir() and day(p.name): paths[day(p.name)].append(p)
    if not paths: raise ValueError('No hay subcarpetas con fechas reconocibles (AAAA-MM-DD o DD-MM-AAAA)')
    start=input('Fecha inicial (AAAA-MM-DD o DD-MM-AAAA; ENTER = todas): ').strip()
    end=input('Fecha final (ENTER = última carpeta disponible): ').strip() if start else ''
    lo=day(start) if start else min(paths); hi=day(end) if end else max(paths)
    if lo is None or hi is None or lo>hi: raise ValueError('Rango inválido')
    selected={d for d in paths if lo<=d<=hi}
    if not selected: raise ValueError('No hay carpetas para el rango')
    print(f'Fechas seleccionadas: {len(selected)} ({min(selected)} a {max(selected)})')
    d2=path_input('Ruta del Excel D2-16 consolidado',ARCHIVO_D216)
    if not d2.is_file() or d2.suffix.lower() not in ('.xlsx','.xlsm'): raise ValueError('Debe indicar un archivo .xlsx o .xlsm existente')
    allow_fx=input('¿Confirmas dividir MTM CLP por tipo de cambio M para filas USD? [s/N]: ').strip().lower()=='s'
    wb=load_workbook(d2,keep_vba=d2.suffix.lower()=='.xlsm')
    # Una segunda lectura conserva los valores cacheados para evaluar fórmulas.
    read=load_workbook(d2,data_only=True,read_only=False)
    try: _, targets=d2_records(read,selected)
    finally: read.close()
    sheet,_=locate_d2(wb)
    banks=[]; warnings=[]; invalid=set()
    for d in sorted(selected):
        if len(paths[d])!=1:
            warnings.append([d,'','; '.join(map(str,paths[d])),'',None,'Carpetas duplicadas para la fecha']); invalid.update((d,k) for k in ('SWAP','FORWARD')); continue
        for kind in ('SWAP','FORWARD'):
            try:
                fs=files_for(paths[d][0],kind)
                if len(fs)!=1:
                    warnings.append([d,kind,str(paths[d][0]),'',None,f'Se esperaba un reporte; encontrados {len(fs)}']); invalid.add((d,kind)); continue
                rr,ww=report(fs[0],kind,d); banks+=rr; warnings+=ww
                # Si alguna fila de contrato no fue leída, no rellenar ese lote.
                if ww: invalid.add((d,kind))
            except Exception as exc:
                warnings.append([d,kind,str(paths[d][0]),'',None,str(exc)]); invalid.add((d,kind))
    bidx=defaultdict(list); tidx=defaultdict(list)
    for b in banks: bidx[key(b)].append(b)
    for t in targets: tidx[key(t)].append(t)
    audit=[]; pending=[]; used=set(); counts=defaultdict(Counter)
    for t in targets:
        k=key(t); candidates=bidx[k]; bank=None; result=None; status=''
        if t['kind'] is None or None in k or t['nom']==0 or t['fund'] not in 'ABCDE' or not t['fund']: status='CLAVE D2 INCOMPLETA'
        elif (t['date'],t['kind']) in invalid: status='REPORTE AUSENTE O CON ERRORES'
        elif not candidates: status='SIN MATCH'
        elif len(candidates)!=1 or len(tidx[k])!=1: status='MATCH AMBIGUO / DUPLICADO'
        else:
            bank=candidates[0]; used.add((bank['file'],bank['sheet'],bank['row']))
            result=converted(bank,t,allow_fx)
            source_cell=sheet.cell(t['row'],16)
            if result is None: status='MONEDA / TIPO DE CAMBIO PENDIENTE'
            elif source_cell.data_type=='f' or (source_cell.value not in (None,'') and num(source_cell.value)!=0): status='VALOR EXISTENTE NO SOBRESCRITO'
            else:
                sheet.cell(t['row'],16,float(result)); status='PROPUESTO EN COPIA'
        counts[t['date']][status]+=1
        item=[t['date'],t['row'],t['fund'],t['kind'],t['id'],t['sub'],t['nom'],t['raw_value'],t['value'],t['ccy'],t['fx'],t['old'],t['admin'],t['sp'],len(candidates),bank['id'] if bank else None,bank['raw_value'] if bank else None,bank['mtm'] if bank else None,-bank['mtm'] if bank else None,result,result-t['admin'] if result is not None and t['admin'] is not None else None,status,bank['file'] if bank else None,bank['sheet'] if bank else None,bank['row'] if bank else None]
        audit.append(item)
        if status!='PROPUESTO EN COPIA': pending.append(item)
    heads=['Fecha informe','Fila D2','Fondo','Producto','ID D2','Fecha suscripción','Nominal','Tasa/precio D2 original','Tasa/precio llave 2d','Moneda D2','TC D2','P original','MTM administradora','MTM SP','Candidatos','ID Santander','Tasa/precio banco original','MTM banco CLP','MTM Cuprum CLP (-1)','MTM propuesto moneda D2','Diferencia vs administradora','Estado','Archivo banco','Hoja banco','Fila banco']
    add_sheet(wb,'Auditoria_SNT',heads,audit); add_sheet(wb,'Pendientes_SNT',heads,pending)
    unused=[[b['date'],b['fund'],b['kind'],b['id'],b['sub'],b['maturity'],b['nom'],b['raw_value'],b['mtm'],-b['mtm'],b['file'],b['sheet'],b['row']] for b in banks if (b['file'],b['sheet'],b['row']) not in used]
    add_sheet(wb,'Banco_sin_pareo',['Fecha','Fondo','Producto','ID','Fecha llave','Vencimiento','Nominal','Tasa/precio','MTM banco CLP','MTM Cuprum CLP','Archivo','Hoja','Fila'],unused)
    add_sheet(wb,'Errores_lectura',['Fecha','Producto','Archivo','Hoja','Fila','Observación'],warnings)
    statuses=sorted({s for c in counts.values() for s in c})
    add_sheet(wb,'Resumen_SNT',['Fecha','Filas Santander D2']+statuses,[[d,sum(counts[d].values())]+[counts[d][s] for s in statuses] for d in sorted(selected)])
    if not targets: print('ADVERTENCIA: no se encontraron filas SNT para las fechas. Revisar código contraparte columna F y fecha informe.')
    out=d2.with_name(f'{d2.stem}_SNT_BORRADOR_{datetime.now():%Y%m%d_%H%M%S_%f}{d2.suffix}')
    wb.save(out); wb.close()
    print(f'\nFilas SNT: {len(targets)} | Propuestas: {len(audit)-len(pending)} | Pendientes: {len(pending)} | Errores de lectura: {len(warnings)}')
    print('Archivo generado:',out)
    print('Revisar equivalencia de fechas, unidad monetaria, llaves y resultados antes de utilizar en informe diario.')


if __name__=='__main__':
    try: main()
    except (Exception,KeyboardInterrupt) as exc:
        print(f'ERROR: {exc}',file=sys.stderr); sys.exit(1)
