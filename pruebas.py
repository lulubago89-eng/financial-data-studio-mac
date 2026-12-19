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
