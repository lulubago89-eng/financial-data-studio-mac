"""Financial Data Studio — extractor de datos (piloto, sin precios de mercado)."""
import json, re, time, threading, webbrowser, zipfile, hashlib, math, io, html, ssl, sys, tempfile, queue
import certifi
from lxml import html as lxml_html
from urllib.parse import urlparse, parse_qs, urljoin
from collections import Counter, defaultdict
from datetime import date, timedelta, datetime
from pathlib import Path
from urllib.request import Request, urlopen
from urllib.error import HTTPError
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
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
 'Resultado_Operativo_Segmentos':('Resultados','flujo',[],[]),
 'EBIT':('Resultados','flujo',['OperatingIncomeLoss'],['ProfitLossFromOperatingActivities']),
 'Utilidad_Antes_Impuestos':('Resultados','flujo',['IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest','IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments'],['ProfitLossBeforeTax']),
 'Impuestos':('Resultados','flujo',['IncomeTaxExpenseBenefit'],['IncomeTaxExpenseContinuingOperations']),
 'Utilidad_Neta_Consolidada':('Resultados','flujo',['ProfitLoss'],['ProfitLoss']),
 'Utilidad_Neta_Accionistas':('Resultados','flujo',['NetIncomeLoss'],['ProfitLossAttributableToOwnersOfParent']),
 'Activos':('Balance','saldo',['Assets'],['Assets']),
 'Activos_Circulantes':('Balance','saldo',['AssetsCurrent'],['CurrentAssets']),
 'Efectivo':('Balance','saldo',['CashAndCashEquivalentsAtCarryingValue'],['CashAndCashEquivalents']),
 'Inventarios':('Balance','saldo',['InventoryNet'],['Inventories']),
 'Cuentas_Cobrar':('Balance','saldo',['AccountsReceivableNetCurrent','ReceivablesNetCurrent','AccountsNotesAndLoansReceivableNetCurrent'],['TradeAndOtherCurrentReceivables']),
 'PP&E':('Balance','saldo',['PropertyPlantAndEquipmentNet'],['PropertyPlantAndEquipment']),
 'Pasivos':('Balance','saldo',['Liabilities'],['Liabilities']),
 'Pasivo_y_Capital_Reportado':('Balance','saldo',['LiabilitiesAndStockholdersEquity'],['EquityAndLiabilities']),
 'Pasivos_Circulantes':('Balance','saldo',['LiabilitiesCurrent'],['CurrentLiabilities']),
 'Capital_Consolidado':('Balance','saldo',['StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest'],['Equity']),
 'Capital_Accionistas':('Balance','saldo',['StockholdersEquity'],['EquityAttributableToOwnersOfParent']),
 'Deuda_Largo_Plazo':('Balance','saldo',['LongTermDebtNoncurrent'],['NoncurrentBorrowings','NoncurrentLoansAndBorrowings']),
 'Deuda_Corto_Plazo':('Balance','saldo',[],['CurrentBorrowings','CurrentLoansAndBorrowings']),
 'Deuda_LP_Porcion_Circulante':('Balance','saldo',['LongTermDebtCurrent'],[]),
 'Prestamos_Corto_Plazo':('Balance','saldo',['ShortTermBorrowings'],[]),
 'Otros_Pasivos_Financieros_CP':('Balance','saldo',[],['OtherCurrentFinancialLiabilities']),
 'Otros_Pasivos_Financieros_LP':('Balance','saldo',[],['OtherNoncurrentFinancialLiabilities']),
 'Arrendamientos_CP':('Balance','saldo',['OperatingLeaseLiabilityCurrent'],['CurrentLeaseLiabilities']),
 'Arrendamientos_LP':('Balance','saldo',['OperatingLeaseLiabilityNoncurrent'],['NoncurrentLeaseLiabilities']),
 'CFO':('Flujo_Efectivo','flujo',['NetCashProvidedByUsedInOperatingActivities','NetCashProvidedByUsedInOperatingActivitiesContinuingOperations'],['CashFlowsFromUsedInOperatingActivities']),
 'CFI':('Flujo_Efectivo','flujo',['NetCashProvidedByUsedInInvestingActivities'],['CashFlowsFromUsedInInvestingActivities']),
 'CFF':('Flujo_Efectivo','flujo',['NetCashProvidedByUsedInFinancingActivities'],['CashFlowsFromUsedInFinancingActivities']),
 'CAPEX_PP&E':('Flujo_Efectivo','flujo',['PaymentsToAcquirePropertyPlantAndEquipment'],['PurchaseOfPropertyPlantAndEquipmentClassifiedAsInvestingActivities']),
 'CAPEX_Activos_Productivos':('Flujo_Efectivo','flujo',['PaymentsToAcquireProductiveAssets'],[]),
 'Depreciacion_Amortizacion':('Flujo_Efectivo','flujo',['DepreciationDepletionAndAmortization','DepreciationAndAmortization'],['AdjustmentsForDepreciationAndAmortisationExpense','DepreciationAndAmortisationExpense']),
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

def sec_fetch(ticker,contact,since=2021,currency='USD',notes=None,progress=None):
 listing=request_json(SEC_TICKERS,contact)
 found=[v for v in listing.values() if v['ticker'].upper()==ticker.upper()]
 if not found: raise ValueError('Ticker no encontrado en el catálogo SEC. Usa el símbolo US exacto (ej. AAPL).')
 cik=int(found[0]['cik_str']); time.sleep(.25)
 url=SEC_FACTS.format(cik=cik)
 doc=request_json(url,contact)
 rows=sec_parse(doc,url)
 is_disney=cik==1744489
 if is_disney:
  for r in rows:
   if r['Campo']=='EBIT':
    r['Campo']='Resultado_Operativo_Segmentos'
    r['Metodo']='Reportado: total de segmentos; NO es EBIT consolidado'
  notes=notes if notes is not None else []
  notes.append('Disney: OperatingIncomeLoss de Company Facts corresponde a resultado por segmentos. Se excluye del EBIT y se reconstruye desde el estado consolidado.')
 if notes is None: notes=[]
 # Company Facts excludes dimensioned values. Retrieve primary filings only when historical coverage is incomplete.
 try:
  rows.extend(sec_supplement(cik,contact,rows,since,currency,notes,progress))
 except Exception as e: notes.append('SEC: no se completó la consulta de reportes originales: '+str(e))
 return doc.get('entityName',found[0]['title']), str(cik), rows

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

def sec_filing_html(url,contact):
 req=Request(url,headers={'User-Agent':f'Financial Data Studio academic {contact}','Accept':'text/html'})
 for attempt in range(3):
  try:
   with urlopen(req,timeout=35,context=ssl.create_default_context(cafile=certifi.where())) as resp:
    payload=resp.read(55_000_001)
    if len(payload)>55_000_000: raise ValueError('Reporte excede 55 MB')
    return payload
  except HTTPError as e:
   if e.code not in (429,500,502,503,504) or attempt==2: raise
   time.sleep(2**(attempt+1))

def lname(node):
 return str(node.tag).split('}')[-1].split(':')[-1].lower()

def qname(s): return s.split(':')[-1].lower()

def ix_number(node):
 # SEC uses dot-decimal, comma thousands; unsupported transforms are rejected.
 fmt=qname(node.get('format',''))
 if fmt and not any(z in fmt for z in ('num-dot-decimal','numdotdecimal','num-zero','numzero','zerodash','numcommadot','num-dot-decimal-in')):
  return None
 v=''.join(node.itertext()).strip().replace(' ','').replace('\u00a0','').replace(',','')
 if v in ('—','–','-') and ('zero' in fmt or 'dash' in fmt): v='0'
 if not re.fullmatch(r'\d+(?:\.\d+)?',v): return None
 try:
  x=float(v)*10**int(node.get('scale','0'))
  if node.get('sign')=='-': x=-x
  return x if math.isfinite(x) else None
 except (ValueError,OverflowError): return None

def sec_inline_parse(payload,source,filing,form,version,entity):
 """Accept only consolidated contexts and explicit, complete service/product pairs in the income statement."""
 tree=lxml_html.fromstring(payload,parser=lxml_html.HTMLParser(no_network=True,huge_tree=False))
 contexts={}; units={}; rows=[]; components=defaultdict(lambda:defaultdict(set))
 for node in tree.iter():
  tag=lname(node)
  if tag=='context':
   dates={lname(x):(x.text or '').strip() for x in node.iter() if lname(x) in ('startdate','enddate','instant','identifier')}
   dims=[(qname(x.get('dimension','')),qname((x.text or '').strip())) for x in node.iter() if lname(x)=='explicitmember']
   typed=any(lname(x)=='typedmember' for x in node.iter())
   ident=dates.get('identifier','')
   if ident.lstrip('0')!=str(entity).lstrip('0'): continue
   contexts[node.get('id')]=(dates.get('startdate',''),dates.get('enddate',dates.get('instant','')),dims,typed)
  elif tag=='unit':
   ms=[qname((x.text or '').strip()).upper() for x in node.iter() if lname(x)=='measure']
   if len(ms)==1 and not any(lname(x)=='divide' for x in node.iter()): units[node.get('id')]=ms[0]
 for node in tree.iter():
  if lname(node)!='nonfraction' or node.get('name') is None: continue
  full=node.get('name').split(':',1)
  if len(full)!=2: continue
  tax,tag=full; ctx=contexts.get(node.get('contextref')); unit=units.get(node.get('unitref')); value=ix_number(node)
  if not ctx or not unit or value is None: continue
  start,end,dims,typed=ctx
  if typed: continue
  match=ALIAS.get((tax,tag))
  if not dims and match:
   r=rec(*match,tag,tax,start,end,unit,value,source,filing,form,version,entity)
   if r: rows.append(r)
   continue
  if tax!='us-gaap' or tag not in ('CostOfGoodsAndServicesSold','CostOfRevenue','CostOfGoodsSold') or len(dims)!=1: continue
  axis,member=dims[0]
  if axis!='productorserviceaxis' or member not in ('productmember','servicemember'): continue
  tr=next((a for a in node.iterancestors() if lname(a)=='tr'),None)
  if tr is None: continue
  label=' '.join(' '.join(tr.itertext()).lower().split())
  target='services' if member=='servicemember' else 'products'
  if not re.search(r'\bcost of '+target+r'\b',label): continue
  table=next((a for a in tr.iterancestors() if lname(a)=='table'),None)
  if table is None: continue
  # Require consolidated statement line items, not a segment or explanatory note.
  table_names={qname(x.get('name','')) for x in table.iter() if lname(x)=='nonfraction'}
  if not any(x in table_names for x in ('netincomeloss','profitloss','operatingincomeloss')): continue
  if not any(x in table_names for x in ('revenues','revenuefromcontractwithcustomerexcludingassessedtax','salesrevenuenet')): continue
  components[(start,end,unit,tag,table)][member].add(abs(value))
 for (start,end,unit,tag,table),pair in components.items():
  if set(pair)!={'productmember','servicemember'} or any(len(vals)!=1 for vals in pair.values()): continue
  value=sum(next(iter(vals)) for vals in pair.values())
  r=rec('Costo_Ventas',50,tag+' [ProductMember + ServiceMember]', 'us-gaap',start,end,unit,value,source,filing,form,version,entity)
  if r:
   r['Metodo']='Derivado: costos de productos + servicios del estado consolidado'
   rows.append(r)
 if str(entity).lstrip('0')=='1744489':
  # Disney's undimensioned OperatingIncomeLoss is the segment total. The main income statement
  # reports income before tax, net interest, equity method income and other nonoperating items.
  rows=[r for r in rows if r['Campo']!='EBIT']
  for tb in tree.iter('table'):
   trows=[tr for tr in tb.iter('tr') if next((a for a in tr.iterancestors() if lname(a)=='table'),None) is tb]
   texts=[' '.join(' '.join(tr.itertext()).split()).lower() for tr in trows]
   if not any(x.startswith('total revenues') for x in texts) or not any(x.startswith('total costs and expenses') for x in texts) or not any('income attributable to the walt disney company' in x or 'income (loss) attributable to the walt disney company' in x for x in texts): continue
   # Require distinct, explicit line items in the same primary statement; avoid blindly treating
   # other income/expense as operating or using segment totals.
   extracted=defaultdict(lambda:defaultdict(set))
   for tr,txt in zip(trows,texts):
    if txt.startswith('total revenues'): field='rev'; tags={'Revenues','RevenueFromContractWithCustomerExcludingAssessedTax'}
    elif txt.startswith('total costs and expenses'): field='cost'; tags={'CostsAndExpenses'}
    elif txt.startswith('restructuring and impairment charges'): field='restruct'; tags={'RestructuringSettlementAndImpairmentProvisions','RestructuringCostsAndAssetImpairmentCharges'}
    else: continue
    for node in tr.iter():
     if lname(node)!='nonfraction': continue
     full=node.get('name','').split(':',1)
     if len(full)!=2 or full[0]!='us-gaap' or full[1] not in tags: continue
     c=contexts.get(node.get('contextref'));unit=units.get(node.get('unitref'));value=ix_number(node)
     if c and not c[2] and not c[3] and unit and value is not None:
      extracted[(c[0],c[1],unit)][field].add(value)
   for (start,end,unit),parts in extracted.items():
    if set(parts)!={'rev','cost','restruct'} or any(len(x)!=1 for x in parts.values()): continue
    val=next(iter(parts['rev']))-next(iter(parts['cost']))-next(iter(parts['restruct']))
    r=rec('EBIT',0,'Ingresos - costos y gastos totales - reestructuracion y deterioros','us-gaap',start,end,unit,val,source,filing,form,version,entity)
    if r:
     r['Metodo']='Derivado: resultado operativo consolidado del estado de resultados (despues de reestructuracion)'
     rows.append(r)
 return rows

def sec_supplement(cik,contact,raw,since,currency,notes,progress):
 target={'Costo_Ventas','Cuentas_Cobrar','CFO','Depreciacion_Amortizacion','Deuda_Largo_Plazo'}
 if cik==1744489: target.add('EBIT')
 if not raw: return []
 # Use official submissions list and recent primary filing documents (no arbitrary URLs).
 meta=request_json(f'https://data.sec.gov/submissions/CIK{cik:010d}.json',contact)
 def entries(block):
  n=len(block.get('accessionNumber',[]))
  for i in range(n):
   def get(k): return (block.get(k) or ['']*n)[i]
   acc=get('accessionNumber'); report=get('reportDate'); form=get('form'); doc=get('primaryDocument'); filed=get('filingDate')
   if form not in ('10-K','10-Q','10-K/A','10-Q/A','20-F','20-F/A','40-F','40-F/A') or not report or int(report[:4])<since: continue
   if not re.fullmatch(r'\d{10}-\d{2}-\d{6}',acc) or not re.fullmatch(r'[A-Za-z0-9_.-]+\.html?',doc,re.I): continue
   yield (report,acc,doc,form,filed)
 fil=meta.get('filings',{}); todo=list(entries(fil.get('recent',{})))
 for block in fil.get('files',[]):
  name=block.get('name','')
  if block.get('filingTo','')[:4]<str(since) or not re.fullmatch(r'CIK\d{10}-submissions-\d+\.json',name): continue
  try: todo.extend(entries(request_json('https://data.sec.gov/submissions/'+name,contact)))
  except Exception as e: notes.append('SEC: archivo histórico de submissions no disponible: '+str(e))
 selected=sorted(set(todo),reverse=True)
 if len(selected)>60: notes.append('SEC: consulta iXBRL limitada a 60 reportes recientes.'); selected=selected[:60]
 # Missing periods only, including annual values and comparable balances.
 existing,_=normalize(raw,currency,since)
 have={(r['Campo'],r['Fin'],r['Periodo']) for r in existing}
 needed=[]
 for report,acc,doc,form,filed in selected:
  period='Anual' if form.startswith(('10-K','20-F','40-F')) else 'Trimestre'
  if any((f,report,'Saldo' if MAP[f][1]=='saldo' else period) not in have for f in target): needed.append((report,acc,doc,form,filed))
 extra=[]; failures=0
 for i,(report,acc,doc,form,filed) in enumerate(needed,1):
  if progress: progress(f'SEC: verificando reporte original {i}/{len(needed)}…')
  url=f'https://www.sec.gov/Archives/edgar/data/{cik}/{acc.replace("-","")}/{doc}'
  time.sleep(.25)
  try: extra.extend(sec_inline_parse(sec_filing_html(url,contact),url,filed,form,acc,str(cik)))
  except Exception as e:
   notes.append(f'SEC: no se pudo leer {url}: {e}'); failures+=1
   if failures>=3 and not extra:
    notes.append('SEC: se detuvo el complemento después de 3 errores; los datos oficiales disponibles se conservaron.'); break
 existing_keys={(r['Campo'],r['Inicio'],r['Fin'],r['Moneda']) for r in raw}
 return [r for r in extra if (r['Campo'],r['Inicio'],r['Fin'],r['Moneda']) not in existing_keys]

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
  best[key]={**choice,'Metodo':choice.get('Metodo','Reportado'),'Valor_Millones':choice['Valor']/1e6}
 # If a balance sheet identity fails due to mixed reporting vintages, recover the latest
 # complete coherent official snapshot. Never infer that an isolated restated line is the entire balance.
 for end in sorted({e for (field,start,e) in best if not start}):
  trio=('Activos','Pasivos','Capital_Consolidado')
  keys=[(f,'',end) for f in trio]
  if not all(k in best for k in keys): continue
  a,l,e=[best[k]['Valor'] for k in keys]
  if abs(a-l-e)<=max(1000,abs(a)*.0001): continue
  versions=defaultdict(lambda:defaultdict(list))
  for (field,start,fin),rs in groups.items():
   if start or fin!=end: continue
   for r in rs:
    if r['Version']: versions[(r['Presentado'],r['Version'],r['Fuente'])][field].append(r)
  for vk,fs in sorted(versions.items(),reverse=True):
   if not all(f in fs for f in trio): continue
   selected={}
   for field,rs in fs.items():
    rank=min(r['Prioridad'] for r in rs); rr=[r for r in rs if r['Prioridad']==rank]
    if len({r['Valor'] for r in rr})==1: selected[field]=rr[0]
   if not all(f in selected for f in trio): continue
   aa,ll,ee=[selected[f]['Valor'] for f in trio]
   if abs(aa-ll-ee)>max(1000,abs(aa)*.0001): continue
   for field,r in selected.items():
    k=(field,'',end)
    if k in best and k not in conflicts:
     best[k]={**r,'Metodo':'Reportado: mismo estado de situacion financiera','Valor_Millones':r['Valor']/1e6}
   warnings.append(f'{end}: se utilizó el reporte completo {vk[2]} ({vk[0]}) para evitar mezcla de reexpresiones de fechas distintas.')
   break
 # Deriva un trimestre solo al restar acumulados con mismo inicio y misma etiqueta/unidad, con duración trimestral exacta.
 for (field,start,end),r in list(best.items()):
  if r['Periodo'] not in ('Acumulado_6M','Acumulado_9M','Anual'): continue
  prior={'Acumulado_6M':'Trimestre','Acumulado_9M':'Acumulado_6M','Anual':'Acumulado_9M'}[r['Periodo']]
  matches=[v for (f,s,e),v in best.items() if f==field and s==start and v['Periodo']==prior and v['Etiqueta']==r['Etiqueta'] and v['Taxonomia']==r['Taxonomia'] and 75<=days((date.fromisoformat(e)+timedelta(days=1)).isoformat(),end)<=105]
  if len(matches)!=1: continue
  prev=matches[0]; qstart=(date.fromisoformat(prev['Fin'])+timedelta(days=1)).isoformat(); k=(field,qstart,end)
  if k in best or k in conflicts: continue
  val=r['Valor']-prev['Valor']; best[k]={**r,'Inicio':qstart,'Periodo':'Trimestre','Valor':val,'Valor_Millones':val/1e6,'Metodo':'Derivado: acumulado actual menos anterior','Fuente':r['Fuente']+' | '+prev['Fuente'],'Version':r['Version']+' / '+prev['Version']}
 # Reconstruct only from compatible consolidated values of the exact same period and currency.
 def derive(field,parts,value,formula):
  a=parts[0]; k=(field,a['Inicio'],a['Fin'])
  if k in best or k in conflicts or not math.isfinite(value): return
  best[k]={**a,'Campo':field,'Estado':MAP[field][0],'Valor':value,'Valor_Millones':value/1e6,'Etiqueta':formula,'Metodo':'Derivado: '+formula,'Fuente':' | '.join(dict.fromkeys(r['Fuente'] for r in parts)),'Version':' / '.join(dict.fromkeys(r['Version'] for r in parts))}
 byperiod=defaultdict(dict)
 for (field,start,end),r in best.items(): byperiod[(start,end)].update({field:r})
 for (start,end),v in byperiod.items():
  if not start and all(f in v for f in ('Activos','Capital_Consolidado')):
   a,e=v['Activos'],v['Capital_Consolidado']; value=a['Valor']-e['Valor']
   if value>=0: derive('Pasivos',[a,e],value,'Activos - capital consolidado (residual; revisar capital temporal)')
  if start and 'Ingresos' in v:
   rev=v['Ingresos']
   if 'Costo_Ventas' in v:
    c=v['Costo_Ventas']; derive('Utilidad_Bruta',[rev,c],rev['Valor']-abs(c['Valor']),'Ingresos - costo de ventas (según alcance de costo original)')
   elif 'Utilidad_Bruta' in v:
    g=v['Utilidad_Bruta']; value=rev['Valor']-g['Valor']
    if value>=0: derive('Costo_Ventas',[rev,g],value,'Ingresos - utilidad bruta')
 data=sorted(best.values(),key=lambda r:(r['Fin'],r['Inicio'],r['Campo']))
 if not data: raise ValueError('No hay datos para esta moneda y periodo. Monedas detectadas: '+', '.join(sorted({x['Moneda'] for x in raw})))
 for field in MAP:
  if not any(r['Campo']==field for r in data): warnings.append(f'{field}: no disponible en el rango elegido; no se sustituye por cero.')
 # Deuda de corto plazo agrupa etiquetas no perfectamente equivalentes: no usar como deuda total sin revisión.
 warnings.append('Deuda: las etiquetas de corto/largo plazo son parciales; verificar préstamos, arrendamientos y vencimientos antes de estimar deuda neta.')
 warnings.append('CAPEX admite el signo de la fuente; verifica la convención. CAPEX_PP&E y CAPEX_Activos_Productivos (definición más amplia) son campos separados; no sumarlos ni sustituirlos automáticamente.')
 warnings.append('CFO: si solo se publica flujo de operaciones continuas se conserva el alcance indicado en Etiqueta; no se suma flujo discontinuado sin identificarlo.')
 warnings.append('Otros pasivos financieros CP/LP se publican por separado; NO equivalen automaticamente a deuda financiera. Arrendamientos tambien se muestran por separado.')
 warnings.append('Costo de ventas: servicios y productos pueden excluir D&A; revisar alcance antes de comparar margen bruto entre empresas.')
 warnings.append('Cuentas por cobrar: los tags pueden incluir otras cuentas netas, no únicamente clientes.')
 warnings.append('Pasivo residual derivado: puede incluir capital temporal si la emisora lo presenta fuera del patrimonio.')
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

def check_output_directory(folder):
 # Comprueba escritura real en la carpeta elegida sin alterar ningún archivo existente.
 folder=Path(folder)
 if not folder.is_dir(): raise ValueError('La carpeta seleccionada no existe.')
 with tempfile.NamedTemporaryFile(prefix='FDS_prueba_',suffix='.xlsx',dir=folder,delete=True) as probe:
  probe.write(b'FDS'); probe.flush()
 return folder

class App(tk.Tk):
 def __init__(self):
  super().__init__(); self.title('Financial Data Studio | Local 0.3.4'); self.geometry('850x700'); self.minsize(700,620); self.configure(bg='#f3f6fa'); self.paths=[]
  self.market=tk.StringVar(value='Estados Unidos (SEC)'); self.ticker=tk.StringVar(value='AAPL'); self.name=tk.StringVar(); self.contact=tk.StringVar(); self.currency=tk.StringVar(value='USD'); self.since=tk.StringVar(value='2021'); self.status=tk.StringVar(value='Selecciona un mercado y genera el archivo Excel.'); self.files_text=tk.StringVar(value='Ningún archivo seleccionado')
  self.output_folder=tk.StringVar(value=str(Path.home()/'Downloads'))
  self.update_existing=tk.BooleanVar(value=False)
  self.events=queue.Queue(); self.running=False; self.started=0; self.current_status=''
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
  label('Carpeta de destino',8); ttk.Entry(frm,textvariable=self.output_folder).grid(row=8,column=1,sticky='ew')
  ttk.Label(frm,text='Puedes copiar y pegar la ruta de una carpeta existente. No se abrirá una ventana de guardado.',wraplength=690).grid(row=9,column=0,columnspan=2,sticky='w')
  ttk.Checkbutton(frm,text='Actualizar Excel existente (en vez de crear una copia nueva)',variable=self.update_existing).grid(row=10,column=0,columnspan=2,sticky='w',pady=5)
  self.button=ttk.Button(frm,text='Generar / actualizar Excel',command=self.run); self.button.grid(row=11,column=0,columnspan=2,sticky='ew',pady=12)
  ttk.Label(frm,textvariable=self.status,wraplength=700).grid(row=12,column=0,columnspan=2,sticky='w'); ttk.Label(frm,text='US y MX: reportes oficiales. México: también puedes importar los archivos históricos.',wraplength=690,foreground='#555555').grid(row=13,column=0,columnspan=2,sticky='w',pady=8)
  self.after(150,self.poll_events)
 def switch(self,event=None):
  mx=self.market.get().startswith('México'); self.currency.set('MXN' if mx else 'USD'); self.ticker.set('' if mx else 'AAPL'); self.name.set(''); self.paths=[]; self.files_text.set('Ningún archivo seleccionado')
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
  folder=self.output_folder.get().strip().strip('"')
  if not folder:
   self.status.set('Escribe la ruta completa de la carpeta de destino.'); return
  update_existing=self.update_existing.get()
  self.button.config(state='disabled'); self.running=True; self.started=time.monotonic()
  self.current_status='Comprobando carpeta de destino…'; self.status.set(self.current_status)
  def work():
   try:
    target_dir=check_output_directory(Path(folder).expanduser())
    dest=target_dir/f'Base_Financiera_{ticker}.xlsx'
    if not update_existing and dest.exists():
     stamp=datetime.now().strftime('%Y%m%d_%H%M%S_%f')
     dest=target_dir/f'Base_Financiera_{ticker}_{stamp}.xlsx'
    self.events.put(('progress','Carpeta autorizada. Conectando con la fuente oficial…'))
    if market.startswith('Estados'):
     notes=[]; company,_,raw=sec_fetch(ticker,contact,since,currency,notes,lambda msg:self.events.put(('progress',msg)))
    elif paths:
     company=name; raw,notes=bmv_import(paths)
     ids={r['Entidad'].upper() for r in raw if r['Entidad']}
     if ids and all(re.fullmatch('[A-Z0-9._-]{1,20}',i) for i in ids) and ids!={ticker}: raise ValueError('Los reportes manuales no corresponden al ticker indicado: '+str(ids))
    else: company,raw,notes=bmv_fetch(ticker,since,lambda msg:self.events.put(('progress',msg)))
    self.events.put(('progress','Homologando datos y guardando Excel…'))
    data,issues=normalize(raw,currency,since); n=spreadsheet(dest,ticker,company,market,raw,data,notes+issues,currency,since)
    msg=f'Excel generado: {n} registros homologados. Revisa la hoja Validaciones.\n{dest}'; self.events.put(('done',msg))
   except Exception as e:
    self.events.put(('error','No se generó el Excel: '+str(e)))
  threading.Thread(target=work,daemon=True).start()
 def poll_events(self):
  try:
   while True:
    kind,msg=self.events.get_nowait()
    self.current_status=msg
    if kind in ('done','error'):
     self.running=False; self.button.config(state='normal')
     self.status.set(msg)
  except queue.Empty: pass
  if self.running:
   self.status.set(f'{self.current_status} ({int(time.monotonic()-self.started)} s)')
  self.after(150,self.poll_events)

def self_test():
    # Prueba empaquetada sin red ni ventana interactiva; no simula disponibilidad SEC/BMV.
    ssl.create_default_context(cafile=certifi.where())
    interpreter=tk.Tcl()
    assert interpreter.eval('info patchlevel')
    row=rec('Ingresos',0,'Revenue','ifrs-full','2026-01-01','2026-03-31','MXN',1000000,'test-sintetico')
    data,issues=normalize([row],'MXN',2026)
    with tempfile.TemporaryDirectory() as folder:
        assert check_output_directory(folder)==Path(folder)
        assert not list(Path(folder).iterdir())
        target=Path(folder)/'test.xlsx'
        spreadsheet(target,'AC','Prueba','MX',[row],data,issues,'MXN',2026)
        wb=load_workbook(target,read_only=True,data_only=True)
        try:
            rows=list(wb['Datos_Homologados'].values)
            assert len(rows)==2 and 1000000 in rows[1]
        finally: wb.close()
    print('OK: ejecutable, Tcl, certificados SSL y exportación XLSX sintética.')

if __name__=='__main__':
    if '--self-test-gui' in sys.argv:
        idx=sys.argv.index('--self-test-gui')
        self_test()
        app=App()
        try:
            app.withdraw()
            app.update_idletasks()
            app.update()
            assert app.winfo_exists()
            with tempfile.TemporaryDirectory() as folder:
                app.output_folder.set(folder)
                app.ticker.set('TEST')
                app.contact.set('test@example.com')
                app.since.set('2026')
                sample=rec('Ingresos',0,'Revenue','us-gaap','2026-01-01','2026-03-31','USD',1000000,'test-sintetico')
                original=globals()['sec_fetch']
                globals()['sec_fetch']=lambda *args,**kwargs: ('Empresa de prueba', '0', [sample])
                try:
                    app.run()
                    deadline=time.monotonic()+20
                    while app.running and time.monotonic()<deadline:
                        app.update(); time.sleep(0.05)
                    assert not app.running, 'La interfaz no terminó'
                    target=Path(folder)/'Base_Financiera_TEST.xlsx'
                    assert target.exists(), app.status.get()
                    wb=load_workbook(target,read_only=True)
                    wb.close()
                finally:
                    globals()['sec_fetch']=original
        finally:
            app.destroy()
        Path(sys.argv[idx+1]).write_text('OK: Tk UI + XLSX + SSL',encoding='utf-8')
    elif '--self-test' in sys.argv: self_test()
    else: App().mainloop()
