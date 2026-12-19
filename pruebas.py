"""Pruebas locales (sin internet) de normalización y exportación."""
import tempfile
from pathlib import Path
from openpyxl import load_workbook
from financial_data_studio import rec, normalize, spreadsheet, bmv_links

def make(start,end,val): return rec('Ingresos',0,'Revenue','ifrs-full',start,end,'MXN',val,'prueba sintética','2026-11-01','XBRL','test','AC')
raw=[make('2026-01-01','2026-03-31',100),make('2026-01-01','2026-06-30',220),make('2026-01-01','2026-09-30',350)]
data,notes=normalize(raw,'MXN',2026)
quarter=[r for r in data if r['Periodo']=='Trimestre']; assert [r['Valor'] for r in quarter]==[100,120,130]
assert any('Activos: no disponible' in w for w in notes)
assert len({(r['Campo'],r['Inicio'],r['Fin']) for r in data})==len(data)
with tempfile.TemporaryDirectory() as d:
 p=Path(d)/'prueba.xlsx'; spreadsheet(p,'AC','Prueba ficticia','MX',raw,data,notes,'MXN',2026)
 wb=load_workbook(p,read_only=True); assert wb['Datos_Homologados'].max_row==len(data)+1; assert 'Validaciones' in wb.sheetnames; wb.close()
print('OK: trimestres derivados, faltantes no inventados, claves únicas y XLSX reabierto.')
from financial_data_studio import controles

def saldo(field,value):
 return rec(field,0,'Prueba','ifrs-full','','2026-09-30','MXN',value,'prueba sintética','2026-11-01','XBRL','test','AC')
values=[saldo('Activos',100000000),saldo('Pasivos',60000000),saldo('Capital_Consolidado',40000000)]
a,b=normalize(values,'MXN',2026); assert controles(a)[0][7]=='OK'
a2,b2=normalize(values[:2],'MXN',2026); assert controles(a2)[0][7]=='N/D'
with tempfile.TemporaryDirectory() as d:
 p=Path(d)/'historico.xlsx'; spreadsheet(p,'AC','Prueba','MX',raw,data,notes,'MXN',2026)
 updated_raw=[make('2026-01-01','2026-03-31',100),make('2026-01-01','2026-06-30',225),make('2026-01-01','2026-09-30',350)]
 updated,notes2=normalize(updated_raw,'MXN',2026)
 spreadsheet(p,'AC','Prueba','MX',updated_raw,updated,notes2,'MXN',2026)
 wb=load_workbook(p,read_only=True); assert wb['Cambios'].max_row>1; wb.close()
 before=p.read_bytes()
 try: spreadsheet(p,'AC','Prueba','MX',raw[:1],data[:1],notes,'MXN',2026)
 except ValueError: pass
 else: raise AssertionError('Se debió proteger el histórico')
 assert p.read_bytes()==before
print('OK: ecuación contable, detección de cambios y protección de histórico ante datos faltantes.')

# Prueba con estructura iXBRL sintética y magnitudes del 10-K 2026 de Disney.
# No afirma haber descargado el 10-K en vivo.
from financial_data_studio import sec_inline_parse, sec_parse, MAP
def ctx(i,member=''):
 dim=f'<xbrldi:explicitMember dimension="us-gaap:ProductOrServiceAxis">us-gaap:{member}</xbrldi:explicitMember>' if member else ''
 return f'<xbrli:context id="{i}"><xbrli:entity><xbrli:identifier>1744489</xbrli:identifier>{dim}</xbrli:entity><xbrli:period><xbrli:startDate>2025-09-28</xbrli:startDate><xbrli:endDate>2026-10-03</xbrli:endDate></xbrli:period></xbrli:context>'
def f(tag,ctx,v): return f'<ix:nonfraction name="us-gaap:{tag}" contextRef="{ctx}" unitRef="usd" format="ixt:num-dot-decimal" scale="6">{v}</ix:nonfraction>'
body=('<html><body>'+ctx('all')+ctx('product','ProductMember')+ctx('service','ServiceMember')+
 '<xbrli:unit id="usd"><xbrli:measure>iso4217:USD</xbrli:measure></xbrli:unit><table>'+
 '<tr><td>Revenue</td><td>'+f('Revenues','all','102,344')+'</td></tr>'+
 '<tr><td>Cost of services (exclusive of depreciation and amortization)</td><td>'+f('CostOfGoodsAndServicesSold','service','57,187')+'</td></tr>'+
 '<tr><td>Cost of products (exclusive of depreciation and amortization)</td><td>'+f('CostOfGoodsAndServicesSold','product','6,243')+'</td></tr>'+
 '<tr><td>Net income</td><td>'+f('NetIncomeLoss','all','9,899')+'</td></tr></table></body></html>')
r=sec_inline_parse(body.encode(),'https://www.sec.gov/Archives/edgar/data/1744489/000174448926000066/dis-20261003.htm','2026-11-20','10-K','test','1744489')
assert any(z['Campo']=='Costo_Ventas' and z['Valor']==63430000000 for z in r),r
d,w=normalize(r,'USD',2026)
assert any(z['Campo']=='Utilidad_Bruta' and z['Valor']==38914000000 for z in d)
assert any(z['Campo']=='Costo_Ventas' and 'productos + servicios' in z['Metodo'] for z in d)
incomplete=body.replace('Cost of products','Other expense')
assert not any(z['Campo']=='Costo_Ventas' for z in sec_inline_parse(incomplete.encode(),'test','2026-11-20','10-K','test','1744489'))
assert not sec_inline_parse(body.encode(),'test','2026-11-20','10-K','test','999999')
doc={'cik':1744489,'facts':{'us-gaap':{'ReceivablesNetCurrent':{'units':{'USD':[{'end':'2026-10-03','val':14000000000,'form':'10-K','filed':'2026-11-20'}]}}}}}
assert sec_parse(doc,'test')[0]['Campo']=='Cuentas_Cobrar'
doc={'facts':{'ifrs-full':{'AdjustmentsForDepreciationAndAmortisationExpense':{'units':{'MXN':[{'start':'2026-01-01','end':'2026-03-31','val':200000000,'form':'20-F','filed':'2026-05-01'}]}}}}}
assert sec_parse(doc,'test')[0]['Campo']=='Depreciacion_Amortizacion'
assert any(z['Campo']=='Pasivos' and z['Valor']==60000000 for z in normalize([saldo('Activos',100000000),saldo('Capital_Consolidado',40000000)],'MXN',2026)[0])
print('OK: iXBRL, costo de servicios + productos, margen bruto, cuenta por cobrar, D&A IFRS, pasivo residual, dimensión incompleta rechazada.')
