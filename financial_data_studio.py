"""Financial Data Studio — extractor de datos (piloto, sin precios de mercado)."""
import json, re, time, threading, webbrowser, zipfile, hashlib, math, io, html, ssl, sys, tempfile
import certifi
from urllib.parse import urlparse, parse_qs, urljoin
from collections import Counter, defaultdict
from datetime import date, timedelta, datetime
from pathlib import Path
from urllib.request import Request, urlopen
from urllib.error import HTTPError
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from xml.etree import ElementTree as ET

SEC_TICKERS='https://www.sec.gov/files/company_tickers.json'
SEC_FACTS='https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json'
BMV='https://www.bmv.com.mx/es/emisoras/archivos-estadar-xbrl'
# campo: (estado, tipo, aliases US GAAP, aliases IFRS); el orden es prioridad.
MAP={
 'Ingresos':('Resultados','flujo',['RevenueFromContractWithCustomerExcludingAssessedTax','Revenues','SalesRevenueNet'],['Revenue']),
 'Costo_Ventas':('Resultados','flujo',['CostOfRevenue','CostOfGoodsAndServicesSold','CostOfGoodsSold'],['CostOfSales']),
 'Utilidad_Bruta':('Resultados','flujo',['GrossProfit'],['GrossProfit']),
 'EBIT':('Resultados','flujo',['OperatingIncomeLoss'],['ProfitLossFromOperatingActivities']),
 'Utilidad_Antes_Impuestos':('Resultados','flujo',['IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest','IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments'],['ProfitLossBeforeTax']),
 'Impuestos':('Resultados','flujo',['IncomeTaxExpenseBenefit'],['IncomeTaxExpenseContinuingOperations']),
 'Utilidad_Neta_Consolidada':('Resultados','flujo',['ProfitLoss'],['ProfitLoss']),
 'Utilidad_Neta_Accionistas':('Resultados','flujo',['NetIncomeLoss'],['ProfitLossAttributableToOwnersOfParent']),
 'Activos':('Balance','saldo',['Assets'],['Assets']),
 'Activos_Circulantes':('Balance','saldo',['AssetsCurrent'],['CurrentAssets']),
 'Efectivo':('Balance','saldo',['CashAndCashEquivalentsAtCarryingValue'],['CashAndCashEquivalents']),
 'Inventarios':('Balance','saldo',['InventoryNet'],['Inventories']),
 'Cuentas_Cobrar':('Balance','saldo',['AccountsReceivableNetCurrent'],['TradeAndOtherCurrentReceivables']),
 'PP&E':('Balance','saldo',['PropertyPlantAndEquipmentNet'],['PropertyPlantAndEquipment']),
 'Pasivos':('Balance','saldo',['Liabilities'],['Liabilities']),
 'Pasivo_y_Capital_Reportado':('Balance','saldo',['LiabilitiesAndStockholdersEquity'],['EquityAndLiabilities']),
 'Pasivos_Circulantes':('Balance','saldo',['LiabilitiesCurrent'],['CurrentLiabilities']),
 'Capital_Consolidado':('Balance','saldo',['StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest'],['Equity']),
 'Capital_Accionistas':('Balance','saldo',['StockholdersEquity'],['EquityAttributableToOwnersOfParent']),
 'Deuda_Largo_Plazo':('Balance','saldo',['LongTermDebtNoncurrent'],['NoncurrentBorrowings']),
 'Deuda_Corto_Plazo':('Balance','saldo',[],['CurrentBorrowings']),
 'Deuda_LP_Porcion_Circulante':('Balance','saldo',['LongTermDebtCurrent'],[]),
 'Prestamos_Corto_Plazo':('Balance','saldo',['ShortTermBorrowings'],[]),
 'CFO':('Flujo_Efectivo','flujo',['NetCashProvidedByUsedInOperatingActivities'],['CashFlowsFromUsedInOperatingActivities']),
 'CFI':('Flujo_Efectivo','flujo',['NetCashProvidedByUsedInInvestingActivities'],['CashFlowsFromUsedInInvestingActivities']),
 'CFF':('Flujo_Efectivo','flujo',['NetCashProvidedByUsedInFinancingActivities'],['CashFlowsFromUsedInFinancingActivities']),
 'CAPEX_PP&E':('Flujo_Efectivo','flujo',['PaymentsToAcquirePropertyPlantAndEquipment'],['PurchaseOfPropertyPlantAndEquipmentClassifiedAsInvestingActivities']),
 'CAPEX_Activos_Productivos':('Flujo_Efectivo','flujo',['PaymentsToAcquireProductiveAssets'],[]),
 'Depreciacion_Amortizacion':('Flujo_Efectivo','flujo',['DepreciationDepletionAndAmortization'],['DepreciationAndAmortisationExpense']),
}
FORMS={'10-K','10-Q','10-K/A','10-Q/A','20-F','20-F/A','40-F','40-F/A','6-K','6-K/A'}
ALIAS={}
for field,(group,typ,us,ifs) in MAP.items():
 for family,tags in [('us-gaap',us),('ifrs-full',ifs)]:
  for rank,tag in enumerate(tags): ALIAS[(family,tag)]=(field,rank)
# La clasificación se basa en fecha de inicio/fin real, no en año calendario ni etiqueta FY del filing.
def days(start,end): return (date.fromisoformat(end)-date.fromisoformat(start)).days+1

def kind(start,end):
 if not start: return 'Saldo'
 n=days(start,end)
 if 75<=n<=105: return 'Trimestre'
 if 165<=n<=200: return 'Acumulado_6M'
 if 255<=n<=295: return 'Acumulado_9M'
 if 345<=n<=385: return 'Anual'
 return 'Otro'

def request_json(url,contact):
 if not re.fullmatch(r'[^\s@]+@[^\s@]+\.[^\s@]+', contact): raise ValueError('Escribe un correo de contacto válido para el User-Agent de la SEC.')
 req=Request(url,headers={'User-Agent':f'Financial Data Studio academic {contact}','Accept':'application/json'})
 for attempt in range(3):
  try:
   with urlopen(req,timeout=35,context=ssl.create_default_context(cafile=certifi.where())) as resp: return json.load(resp)
  except HTTPError as e:
   if e.code not in (429,500,502,503,504) or attempt==2: raise
   time.sleep(2**(attempt+1))

def sec_fetch(ticker,contact):
 listing=request_json(SEC_TICKERS,contact)
 found=[v for v in listing.values() if v['ticker'].upper()==ticker.upper()]
 if not found: raise ValueError('Ticker no encontrado en el catálogo SEC. Usa el símbolo US exacto (ej. AAPL).')
 cik=int(found[0]['cik_str']); time.sleep(.25)
 url=SEC_FACTS.format(cik=cik)
 doc=request_json(url,contact)
 return doc.get('entityName',found[0]['title']), str(cik), sec_parse(doc,url)

def rec(field,rank,tag,tax,start,end,unit,value,source,filing='',form='',version='',entity=''):
 if not end or not re.fullmatch(r'[A-Z]{3}',unit): return None
 if not isinstance(value,(int,float)) or not math.isfinite(value): return None
 try:
  date.fromisoformat(end)
  if start: date.fromisoformat(start)
  p=kind(start,end)
 except ValueError: return None
 if MAP[field][1]=='saldo' and start or MAP[field][1]=='flujo' and not start: return None
 if p=='Otro': return None
 return dict(Campo=field,Estado=MAP[field][0],Inicio=start or '',Fin=end,Periodo=p,Moneda=unit,Valor=value,Taxonomia=tax,Etiqueta=tag,Fuente=source,Presentado=filing,Formulario=form,Version=version,Entidad=entity,Prioridad=rank)

def sec_parse(doc,url):
 rows=[]
 for tax,concepts in doc.get('facts',{}).items():
  for tag,concept in concepts.items():
   match=ALIAS.get((tax,tag))
   if not match: continue
   for unit,facts in concept.get('units',{}).items():
    for f in facts:
     if f.get('form') not in FORMS: continue
     r=rec(*match,tag,tax,f.get('start'),f.get('end'),unit,f.get('val'),url,f.get('filed',''),f.get('form',''),f.get('accn',''),str(doc.get('cik','')))
     if r: rows.append(r)
 return rows

def local(tag): return tag.split('}')[-1]
def xbrl_parse(data,source,version):
 if len(data)>50_000_000 or b'<!DOCTYPE' in data.upper() or b'<!ENTITY' in data.upper(): raise ValueError('XML no permitido por seguridad')
 root=ET.fromstring(data)
 if local(root.tag)!='xbrl': return []
 contexts={}; units={}
 for node in root:
  tag=local(node.tag)
  if tag=='context':
   # Evita segmentos, dimensiones, y escenarios no comparables.
   if any(local(x.tag) in ('explicitMember','typedMember','segment','scenario') and (len(x)>0 or (x.text or '').strip()) for x in node.iter()): continue
   vals={local(x.tag):(x.text or '').strip() for x in node.iter() if local(x.tag) in ('startDate','endDate','instant','identifier')}
   contexts[node.attrib.get('id')]=(vals.get('startDate',''),vals.get('endDate',vals.get('instant','')),vals.get('identifier',''))
  elif tag=='unit':
   measures=[(x.text or '').strip() for x in node.iter() if local(x.tag)=='measure']
   if len(measures)==1 and not any(local(x.tag)=='divide' for x in node.iter()): units[node.attrib.get('id')]=measures[0].split(':')[-1]
 out=[]
 for node in root:
  if 'contextRef' not in node.attrib or 'unitRef' not in node.attrib: continue
  ns=node.tag.split('}')[0].lstrip('{'); tag=local(node.tag)
  tax='ifrs-full' if ('ifrs.org' in ns.lower() or 'ifrs-full' in ns.lower()) else ('us-gaap' if 'fasb.org' in ns.lower() else '')
  match=ALIAS.get((tax,tag)); ctx=contexts.get(node.attrib['contextRef']); unit=units.get(node.attrib['unitRef'])
  if not match or not ctx or not unit: continue
  try: val=float((node.text or '').strip())
  except ValueError: continue
  r=rec(*match,tag,tax,ctx[0],ctx[1],unit,val,source,'','XBRL',version,ctx[2])
  if r: out.append(r)
 return out

def bmv_json(data,source,version,filing=''):
 doc=json.loads(data); out=[]
 if not isinstance(doc,dict) or 'HechosPorId' not in doc: return out
 contexts=doc.get('ContextosPorId',{}); units=doc.get('UnidadesPorId',{})
 for f in doc['HechosPorId'].values():
  tag=f.get('NombreConcepto',''); ns=f.get('EspacioNombres') or ''
  tax='ifrs-full' if 'ifrs.org' in ns.lower() and 'ifrs-full' in ns.lower() else ''
  match=ALIAS.get((tax,tag)); c=contexts.get(f.get('IdContexto'),{}); u=units.get(f.get('IdUnidad'),{})
  if not match or not c or c.get('ContieneInformacionDimensional') or c.get('ValoresDimension') or f.get('EsValorNil'): continue
  measures=u.get('Medidas') or []
  if len(measures)!=1 or u.get('MedidasDenominador'): continue
  per=c.get('Periodo') or {}; start=(per.get('FechaInicio') or '')[:10]; end=(per.get('FechaFin') or per.get('FechaInstante') or '')[:10]
  try: val=float(f.get('ValorNumerico'))
  except (ValueError,TypeError): continue
  r=rec(*match,tag,tax,start,end,measures[0].get('Nombre',''),val,source,filing,'BMV XBRL',version,(c.get('Entidad') or {}).get('Id',''))
  if r:
   # BMV publica también doce meses móviles. No confundir con el año calendario.
   if r['Periodo']=='Anual' and not (start[5:]=='01-01' and end[5:]=='12-31'): r['Periodo']='12M_moviles'
   out.append(r)
 return out

def parse_bmv_bytes(data,source,filing=''):
 version=hashlib.sha256(data).hexdigest()[:16]; rows=[]
 stream=io.BytesIO(data)
 if zipfile.is_zipfile(stream):
  with zipfile.ZipFile(stream) as z:
   for info in z.infolist():
    ext=Path(info.filename).suffix.lower()
    if ext not in ('.json','.xml','.xbrl') or info.file_size>50_000_000: continue
    payload=z.read(info)
    rr=bmv_json(payload,source,version,filing) if ext=='.json' else xbrl_parse(payload,source,version)
    rows.extend(rr)
 else:
  rows=bmv_json(data,source,version,filing) if data.lstrip().startswith(b'{') else xbrl_parse(data,source,version)
 return rows

def bmv_import(paths):
 rows=[]; warnings=[]
 for p in map(Path,paths):
  rr=parse_bmv_bytes(p.read_bytes(),p.name)
  if not rr: warnings.append(f'{p.name}: no se detectaron conceptos estándar; revisar archivo.')
  rows.extend(rr)
 entities={r['Entidad'] for r in rows if r['Entidad']}
 if len(entities)>1: raise ValueError(f'Se detectaron diversas entidades XBRL ({", ".join(sorted(entities))}). Selecciona reportes de una sola empresa.')
 if not rows: raise ValueError('No se encontraron datos XBRL compatibles en los reportes seleccionados.')
 return rows,warnings

def get_bytes(url,limit=60_000_000):
 req=Request(url,headers={'User-Agent':'Financial Data Studio academic/1.0','Accept':'*/*'})
 with urlopen(req,timeout=45,context=ssl.create_default_context(cafile=certifi.where())) as response:
  payload=response.read(limit+1)
  if len(payload)>limit: raise ValueError('Archivo demasiado grande; importa el archivo manualmente.')
  return payload

def bmv_links(page,ticker,since):
 # Los enlaces de descarga están publicados en el visor oficial BMV. No se usa una API privada.
 result=[]; company=''
 for row in re.findall(r'<tr\b[^>]*>(.*?)</tr>',page,re.I|re.S):
  cells=re.findall(r'<td\b[^>]*>(.*?)</td>',row,re.I|re.S)
  if len(cells)<4: continue
  clean=lambda x:html.unescape(re.sub(r'<[^>]+>',' ',x)).strip()
  if clean(cells[0]).upper()!=ticker.upper(): continue
  company=clean(cells[1]); stamp=re.search(r'(\d{2}/\d{2}/\d{4})',clean(cells[2])); published=datetime.strptime(stamp.group(1),'%d/%m/%Y').date().isoformat() if stamp else ''
  for href in re.findall(r'href=["\']([^"\']+)["\']',cells[3],re.I):
   q=parse_qs(urlparse(html.unescape(href)).query).get('docins',[''])[0]
   # Se prioriza el reporte trimestral: Q4 contiene las cifras anuales y evita los anexos extensos.
   m=re.fullmatch(r'\.\./ifrsxbrl/(ifrsxbrl_\d+_(\d{4})-0[1-4][a-z]?_\d+\.zip)',q,re.I)
   if not m or int(m.group(2))<since: continue
   url='https://www.bmv.com.mx/docs-pub/ifrsxbrl/'+m.group(1)
   result.append((url,published))
 return company,list(dict.fromkeys(result))

def bmv_fetch(ticker,since,progress=None):
 page=get_bytes(BMV,15_000_000).decode('utf-8',errors='replace'); company,links=bmv_links(page,ticker,since)
 if not links: raise ValueError('No se localizaron reportes trimestrales BMV para ese ticker y años. Descárgalos del portal e importa los ZIP manualmente.')
 rows=[]; notes=[]
 for index,(url,published) in enumerate(links,1):
  if progress: progress(f'BMV: descargando reporte {index} de {len(links)}…')
  payload=get_bytes(url); rr=parse_bmv_bytes(payload,url,published)
  if not rr: raise ValueError(f'El reporte {url} no contiene información compatible; no se sustituyó el Excel anterior. Usa importación manual para investigar.')
  entities={r['Entidad'].upper() for r in rr if r['Entidad']}
  if entities and entities!={ticker.upper()}: raise ValueError('El reporte no corresponde al ticker solicitado: '+str(entities))
  rows.extend(rr); time.sleep(.25)
 return company,rows,notes

def normalize(raw,currency,since):
 # Selección por concepto y fechas exactas; el filing más reciente prevalece dentro de la etiqueta prioritaria.
 groups=defaultdict(list); warnings=[]; conflicts=set()
 for r in raw:
  if r['Moneda']==currency and int(r['Fin'][:4])>=since: groups[(r['Campo'],r['Inicio'],r['Fin'])].append(r)
 best={}
 for key,rs in groups.items():
  rank=min(r['Prioridad'] for r in rs); eligible=[r for r in rs if r['Prioridad']==rank]
  presented=max(r['Presentado'] for r in eligible); eligible=[r for r in eligible if r['Presentado']==presented]
  vals={r['Valor'] for r in eligible}
  if len(vals)>1:
   warnings.append(f'{key}: valores en conflicto de misma prioridad/fecha; no se eligió dato. Revisar originales.')
   conflicts.add(key); continue
  choice=sorted(eligible,key=lambda r:(r['Etiqueta'],r['Fuente'],r['Version']))[-1]
  best[key]={**choice,'Metodo':'Reportado','Valor_Millones':choice['Valor']/1e6}
 # Deriva un trimestre solo al restar acumulados con mismo inicio y misma etiqueta/unidad, con duración trimestral exacta.
 for (field,start,end),r in list(best.items()):
  if r['Periodo'] not in ('Acumulado_6M','Acumulado_9M','Anual'): continue
  prior={'Acumulado_6M':'Trimestre','Acumulado_9M':'Acumulado_6M','Anual':'Acumulado_9M'}[r['Periodo']]
  matches=[v for (f,s,e),v in best.items() if f==field and s==start and v['Periodo']==prior and v['Etiqueta']==r['Etiqueta'] and v['Taxonomia']==r['Taxonomia'] and 75<=days((date.fromisoformat(e)+timedelta(days=1)).isoformat(),end)<=105]
  if len(matches)!=1: continue
  prev=matches[0]; qstart=(date.fromisoformat(prev['Fin'])+timedelta(days=1)).isoformat(); k=(field,qstart,end)
  if k in best or k in conflicts: continue
  val=r['Valor']-prev['Valor']; best[k]={**r,'Inicio':qstart,'Periodo':'Trimestre','Valor':val,'Valor_Millones':val/1e6,'Metodo':'Derivado: acumulado actual menos anterior','Fuente':r['Fuente']+' | '+prev['Fuente'],'Version':r['Version']+' / '+prev['Version']}
 data=sorted(best.values(),key=lambda r:(r['Fin'],r['Inicio'],r['Campo']))
 if not data: raise ValueError('No hay datos para esta moneda y periodo. Monedas detectadas: '+', '.join(sorted({x['Moneda'] for x in raw})))
 for field in MAP:
  if not any(r['Campo']==field for r in data): warnings.append(f'{field}: no disponible en el rango elegido; no se sustituye por cero.')
 # Deuda de corto plazo agrupa etiquetas no perfectamente equivalentes: no usar como deuda total sin revisión.
 warnings.append('Deuda: las etiquetas de corto/largo plazo son parciales; verificar préstamos, arrendamientos y vencimientos antes de estimar deuda neta.')
 warnings.append('CAPEX admite el signo de la fuente; verifica la convención. CAPEX_PP&E y CAPEX_Activos_Productivos (definición más amplia) son campos separados; no sumarlos ni sustituirlos automáticamente.')
 warnings.append('Capital y utilidad de accionistas versus consolidada son conceptos separados; no se sustituyen entre sí.')
 return data,warnings

def controles(data):
 """Controles de consistencia; N/D nunca se confunde con un resultado aprobado."""
 by=defaultdict(dict); out=[]
 for r in data: by[(r['Inicio'],r['Fin'],r['Periodo'],r['Moneda'])][r['Campo']]=r['Valor']
 for (start,end,period,currency),v in sorted(by.items()):
  if period=='Saldo':
   if all(x in v for x in ['Activos','Pasivo_y_Capital_Reportado']):
    diff=v['Activos']-v['Pasivo_y_Capital_Reportado']; tolerance=max(1000,abs(v['Activos'])*.0001)
    out.append([start,end,period,currency,'Activos - total pasivo y capital reportado',diff/1e6,tolerance/1e6,'OK' if abs(diff)<=tolerance else 'REVISAR','Contraste de dos etiquetas oficiales; no sustituye el control de sus componentes.'])
   needed=['Activos','Pasivos','Capital_Consolidado']
   if all(x in v for x in needed):
    diff=v['Activos']-v['Pasivos']-v['Capital_Consolidado']; tolerance=max(1000,abs(v['Activos'])*.0001)
    out.append([start,end,period,currency,'Activos - Pasivos - Capital consolidado',diff/1e6,tolerance/1e6,'OK' if abs(diff)<=tolerance else 'REVISAR','Tolerancia: 0.01% de activos o 1,000 unidades, la mayor.'])
   else: out.append([start,end,period,currency,'Ecuación contable',None,None,'N/D','Faltan: '+', '.join(x for x in needed if x not in v)])
  elif any(x in v for x in ('Ingresos','Costo_Ventas','Utilidad_Bruta')):
   needed=['Ingresos','Costo_Ventas','Utilidad_Bruta']
   if all(x in v for x in needed):
    diff=v['Ingresos']-(v['Costo_Ventas'] if v['Costo_Ventas']>=0 else -v['Costo_Ventas'])-v['Utilidad_Bruta']; tolerance=max(1000,abs(v['Ingresos'])*.0001)
    out.append([start,end,period,currency,'Ingresos - costo absoluto - utilidad bruta',diff/1e6,tolerance/1e6,'OK' if abs(diff)<=tolerance else 'REVISAR','Control orientativo; confirmar signos y definición del costo.'])
   else: out.append([start,end,period,currency,'Utilidad bruta',None,None,'N/D','Faltan: '+', '.join(x for x in needed if x not in v)])
 return out

def historial_anterior(path,ticker,market,currency,data):
 """Detecta cambios y protege históricos; no modifica el archivo anterior si faltan claves."""
 path=Path(path)
 if not path.exists(): return []
 try:
  wb=load_workbook(path,read_only=True,data_only=True)
  try:
   rows=wb['Datos_Homologados'].iter_rows(values_only=True); headers=next(rows); required=['Ticker','Mercado','Moneda','Campo','Inicio','Fin','Valor']; ix={x:headers.index(x) for x in required}
   old={}
   for rr in rows:
    if not rr[ix['Campo']]: continue
    if str(rr[ix['Ticker']]).upper()!=ticker.upper() or rr[ix['Mercado']]!=market or rr[ix['Moneda']]!=currency: raise ValueError('El archivo anterior pertenece a otro ticker, mercado o moneda. Guarda con otro nombre.')
    key=(rr[ix['Campo']],rr[ix['Inicio']] or '',rr[ix['Fin']]); old[key]=rr[ix['Valor']]
  finally: wb.close()
 except (KeyError,StopIteration) as e: raise ValueError('El Excel existente no tiene el formato compatible. Guarda con otro nombre.') from e
 new={(r['Campo'],r['Inicio'],r['Fin']):r['Valor'] for r in data}
 missing=set(old)-set(new)
 if missing: raise ValueError(f'La nueva descarga no contiene {len(missing)} claves previas. No se sustituirá el histórico; guarda con otro nombre para revisar diferencias.')
 return [[*k,old[k],new[k],new[k]-old[k],'Cifra modificada: revisar fuente/reexpresión'] for k in sorted(old) if old[k]!=new[k]]+[[*k,None,new[k],None,'Nuevo dato'] for k in sorted(set(new)-set(old))]

FIELDS=['Campo','Estado','Inicio','Fin','Periodo','Moneda','Valor_Millones','Valor','Metodo','Taxonomia','Etiqueta','Fuente','Presentado','Formulario','Version','Entidad','Prioridad']
def spreadsheet(path,ticker,name,market,raw,data,warnings,currency,since):
 cambios=historial_anterior(path,ticker,market,currency,data)
 checks=controles(data)
 wb=Workbook(); wb.remove(wb.active)
 def tab(title,cols,rows):
  ws=wb.create_sheet(title); ws.append(cols)
  for row in rows:
   ws.append(row)
   for cell in ws[ws.max_row]:
    if isinstance(cell.value,str) and cell.value.startswith(('=','+','-','@')): cell.data_type='s'
  ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
  for c in ws[1]: c.fill=PatternFill('solid',fgColor='174575'); c.font=Font(name='Calibri',color='FFFFFF',bold=True); c.alignment=Alignment(vertical='center')
  ws.row_dimensions[1].height=24
  for i,col in enumerate(cols,1):
   vals=[len(str(ws.cell(j,i).value or '')) for j in range(1,min(ws.max_row,100)+1)]
   ws.column_dimensions[get_column_letter(i)].width=min(62,max(15,max(vals,default=10)+2))
   if col=='Valor_Millones':
    for c in ws[get_column_letter(i)][1:]: c.number_format='#,##0.00;[Red](#,##0.00);0.00'
  return ws
 tab('Empresa',['Campo','Valor'],[['Ticker',ticker],['Nombre',name],['Mercado',market],['Moneda original',currency],['Desde año de cierre',since],['Actualizado',datetime.now().isoformat(timespec='seconds')],['Última fecha de cierre disponible',max(r['Fin'] for r in data)],['Controles a revisar',sum(r[7]=='REVISAR' for r in checks)],['Observaciones','Piloto. No contiene precios bursátiles. No usar sin revisión contable.'],['Unidades','Valor = unidad monetaria original; Valor_Millones = millones.'],['Periodos','Usar Inicio y Fin; anual, trimestre, acumulados y saldos no se suman entre sí.']])
 identity=['Ticker','Empresa','Mercado']; identity_values=[ticker,name,market]
 tab('Datos_Homologados',identity+FIELDS,[identity_values+[r.get(c) for c in FIELDS] for r in data])
 for group in ['Resultados','Balance','Flujo_Efectivo']:
  tab(group,identity+FIELDS,[identity_values+[r.get(c) for c in FIELDS] for r in data if r['Estado']==group])
 rawcols=[c for c in FIELDS if c not in ('Valor_Millones','Metodo')]
 tab('Datos_Originales',identity+rawcols,[identity_values+[r.get(c) for c in rawcols] for r in raw if int(r['Fin'][:4])>=since])
 tab('Diccionario',['Campo','Estado','Tipo','US GAAP','IFRS'],[[f,g,t,', '.join(us),', '.join(ifs)] for f,(g,t,us,ifs) in MAP.items()])
 tab('Validaciones',['Advertencia'],[[w] for w in warnings]); tab('Controles',['Inicio','Fin','Periodo','Moneda','Control','Diferencia_millones','Tolerancia_millones','Resultado','Detalle'],checks); tab('Cambios',['Campo','Inicio','Fin','Valor_anterior','Valor_nuevo','Diferencia','Nota'],cambios); tab('Fuentes',['Mercado','URL'],[['US',SEC_TICKERS],['US','https://www.sec.gov/edgar/search/'],['MX',BMV]])
 path=Path(path); tmp=path.with_name(path.stem+'.tmp.xlsx'); wb.save(tmp); tmp.replace(path)
 return len(data)

class App(tk.Tk):
 def __init__(self):
  super().__init__(); self.title('Financial Data Studio | Local 0.2'); self.geometry('780x580'); self.minsize(670,520); self.configure(bg='#f3f6fa'); self.paths=[]
  self.market=tk.StringVar(value='Estados Unidos (SEC)'); self.ticker=tk.StringVar(value='AAPL'); self.name=tk.StringVar(); self.contact=tk.StringVar(); self.currency=tk.StringVar(value='USD'); self.since=tk.StringVar(value='2021'); self.status=tk.StringVar(value='Selecciona un mercado y genera el archivo Excel.'); self.files_text=tk.StringVar(value='Ningún archivo seleccionado')
  header=tk.Frame(self,bg='#174575',padx=24,pady=18); header.pack(fill='x'); tk.Label(header,text='Financial Data Studio',font=('Arial',22,'bold'),fg='white',bg='#174575').pack(anchor='w'); tk.Label(header,text='Datos financieros oficiales · Excel estandarizado',fg='white',bg='#174575',font=('Arial',11)).pack(anchor='w')
  frm=ttk.Frame(self,padding=20); frm.pack(fill='both',expand=True); frm.columnconfigure(1,weight=1)
  def label(s,row): ttk.Label(frm,text=s).grid(row=row,column=0,sticky='w',pady=6,padx=(0,15))
  label('Mercado',0); markets=ttk.Combobox(frm,textvariable=self.market,values=['Estados Unidos (SEC)','México (BMV / XBRL)'],state='readonly'); markets.grid(row=0,column=1,sticky='ew'); markets.bind('<<ComboboxSelected>>',self.switch)
  label('Ticker',1); ttk.Entry(frm,textvariable=self.ticker).grid(row=1,column=1,sticky='ew')
  label('Nombre (solo importación manual)',2); ttk.Entry(frm,textvariable=self.name).grid(row=2,column=1,sticky='ew')
  label('Correo de contacto SEC',3); ttk.Entry(frm,textvariable=self.contact).grid(row=3,column=1,sticky='ew')
  label('Moneda reportada',4); ttk.Combobox(frm,textvariable=self.currency,values=['USD','MXN','EUR','CAD','BRL'],state='readonly').grid(row=4,column=1,sticky='ew')
  label('Año inicial (fecha de cierre)',5); ttk.Entry(frm,textvariable=self.since).grid(row=5,column=1,sticky='ew')
  self.bmv_frame=ttk.Frame(frm); self.bmv_frame.grid(row=6,column=0,columnspan=2,sticky='ew',pady=8)
  ttk.Button(self.bmv_frame,text='Abrir portal oficial BMV',command=lambda:webbrowser.open(BMV)).pack(side='left',padx=(0,8)); ttk.Button(self.bmv_frame,text='Importar ZIP/JSON/XML (opcional)',command=self.select).pack(side='left'); ttk.Label(frm,textvariable=self.files_text,wraplength=650).grid(row=7,column=0,columnspan=2,sticky='w')
  self.button=ttk.Button(frm,text='Generar / actualizar Excel',command=self.run); self.button.grid(row=8,column=0,columnspan=2,sticky='ew',pady=15)
  ttk.Label(frm,textvariable=self.status,wraplength=650).grid(row=9,column=0,columnspan=2,sticky='w'); ttk.Label(frm,text='US y MX: descarga automática de reportes oficiales.\nMéxico: alternativa manual si cambia el portal; incluye todos los archivos históricos.',wraplength=650,foreground='#555555').grid(row=10,column=0,columnspan=2,sticky='w',pady=12)
 def switch(self,event=None):
  mx=self.market.get().startswith('México'); self.currency.set('MXN' if mx else 'USD'); self.ticker.set('AC' if mx else 'AAPL'); self.name.set(''); self.paths=[]; self.files_text.set('Ningún archivo seleccionado')
 def select(self):
  self.paths=list(filedialog.askopenfilenames(filetypes=[('Reportes XBRL','*.zip *.xml *.xbrl *.json'),('Todos','*.*')]))
  self.files_text.set(f'{len(self.paths)} archivos seleccionados (incluye todos los históricos).')
 def run(self):
  market=self.market.get(); ticker=self.ticker.get().strip().upper(); name=self.name.get().strip(); contact=self.contact.get().strip(); currency=self.currency.get(); paths=list(self.paths)
  try:
   since=int(self.since.get()); assert 1990<=since<=date.today().year
   if not re.fullmatch('[A-Z0-9.\u002d_]{1,20}',ticker): raise ValueError('Ticker inválido')
   if market.startswith('México') and paths and not name: raise ValueError('Para importación manual escribe el nombre de la emisora.')
   if market.startswith('Estados') and not re.fullmatch(r'[^\s@]+@[^\s@]+\.[^\s@]+',contact): raise ValueError('Escribe tu correo para identificar las solicitudes a la SEC.')
  except (ValueError,AssertionError) as e: messagebox.showerror('Revisa los campos',str(e) or 'Año inicial inválido'); return
  dest=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile=f'Base_Financiera_{ticker}.xlsx',filetypes=[('Excel','*.xlsx')]);
  if not dest: return
  self.button.config(state='disabled'); self.status.set('Procesando información. Espera…')
  def work():
   try:
    if market.startswith('Estados'): company,_,raw=sec_fetch(ticker,contact); notes=[]
    elif paths:
     company=name; raw,notes=bmv_import(paths)
     ids={r['Entidad'].upper() for r in raw if r['Entidad']}
     if ids and all(re.fullmatch('[A-Z0-9._-]{1,20}',i) for i in ids) and ids!={ticker}: raise ValueError('Los reportes manuales no corresponden al ticker indicado: '+str(ids))
    else: company,raw,notes=bmv_fetch(ticker,since,lambda msg:self.after(0,lambda m=msg:self.status.set(m)))
    data,issues=normalize(raw,currency,since); n=spreadsheet(dest,ticker,company,market,raw,data,notes+issues,currency,since)
    msg=f'Excel generado: {n} registros homologados. Revisa la hoja Validaciones.\n{dest}'; self.after(0,lambda:self.finish(msg))
   except Exception as e:
    msg=str(e); self.after(0,lambda:self.finish('No se generó el Excel: '+msg,True))
  threading.Thread(target=work,daemon=True).start()
 def finish(self,msg,error=False):
  self.status.set(msg); self.button.config(state='normal'); (messagebox.showerror if error else messagebox.showinfo)('Financial Data Studio',msg)

def self_test():
    # Prueba empaquetada sin red ni ventana interactiva; no simula disponibilidad SEC/BMV.
    ssl.create_default_context(cafile=certifi.where())
    interpreter=tk.Tcl()
    assert interpreter.eval('info patchlevel')
    row=rec('Ingresos',0,'Revenue','ifrs-full','2026-01-01','2026-03-31','MXN',1000000,'test-sintetico')
    data,issues=normalize([row],'MXN',2026)
    with tempfile.TemporaryDirectory() as folder:
        target=Path(folder)/'test.xlsx'
        spreadsheet(target,'AC','Prueba','MX',[row],data,issues,'MXN',2026)
        wb=load_workbook(target,read_only=True,data_only=True)
        try:
            rows=list(wb['Datos_Homologados'].values)
            assert len(rows)==2 and 1000000 in rows[1]
        finally: wb.close()
    print('OK: ejecutable, Tcl, certificados SSL y exportación XLSX sintética.')

if __name__=='__main__':
    if '--self-test' in sys.argv: self_test()
    else: App().mainloop()
