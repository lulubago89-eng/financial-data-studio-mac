"""Prueba de cobertura de fuentes oficiales: 10 US y 10 MX, no es auditoría contable."""
import argparse, concurrent.futures as cf, collections, json, time
from pathlib import Path
import financial_data_studio as f
US=['AAPL','MSFT','NVDA','AMZN','GOOGL','KO','PEP','WMT','COST','MCD']
MX=['AC','BIMBO','CEMEX','FEMSA','WALMEX','AMX','GMEXICO','GAP','ASUR','KOF']
CORE=['Ingresos','EBIT','Utilidad_Neta_Accionistas','Activos','Pasivos','Capital_Accionistas','CFO','CAPEX_PP&E']
def examine(name,ticker,market,raw,since):
 currency=collections.Counter(r['Moneda'] for r in raw if int(r['Fin'][:4])>=since).most_common(1)[0][0]
 data,notes=f.normalize(raw,currency,since)
 # Último cierre para balance, último reporte de resultados y CFO en ventanas independientes.
 latest={}
 for field in CORE:
  rows=[r for r in data if r['Campo']==field]
  if rows:
   target=max(r['Fin'] for r in rows)
   latest[field]=target
 balance={r['Campo']:r['Valor'] for r in data if r['Periodo']=='Saldo' and r['Fin']==max((r['Fin'] for r in data if r['Periodo']=='Saldo'),default='')}
 diff=None
 if all(k in balance for k in ['Activos','Pasivos','Capital_Consolidado']):
  diff=(balance['Activos']-balance['Pasivos']-balance['Capital_Consolidado'])/max(abs(balance['Activos']),1)*100
 # verifica que cada renglon reportado se corresponda con un hecho original exacto, no valida la contabilidad subyacente.
 keys={(r['Campo'],r['Inicio'],r['Fin'],r['Moneda'],r['Valor'],r['Etiqueta'],r['Fuente']) for r in raw}
 trace=all((r['Campo'],r['Inicio'],r['Fin'],r['Moneda'],r['Valor'],r['Etiqueta'],r['Fuente']) in keys for r in data if r['Metodo']=='Reportado')
 return dict(mercado=market,ticker=ticker,empresa=name,moneda=currency,registros=len(data),campos_core=len(latest),core_faltantes=[k for k in CORE if k not in latest],periodo_mas_reciente=max(r['Fin'] for r in data),fechas_por_campo=latest,descuadre_balance_pct=diff,trazabilidad=trace,advertencias=len(notes),fuentes=sorted({r['Fuente'] for r in raw}),resultado='Procesado')
def main():
 ap=argparse.ArgumentParser(); ap.add_argument('--correo',required=True); ap.add_argument('--desde',type=int,default=2026); ap.add_argument('--salida',default='resultados_prueba.json'); args=ap.parse_args()
 listing=f.request_json(f.SEC_TICKERS,args.correo); lookup={v['ticker'].upper():v for v in listing.values()}; page=f.get_bytes(f.BMV,15_000_000).decode('utf-8',errors='replace')
 def us(ticker):
  v=lookup[ticker]; url=f.SEC_FACTS.format(cik=int(v['cik_str'])); doc=f.request_json(url,args.correo); return examine(doc.get('entityName',v['title']),ticker,'US',f.sec_parse(doc,url),args.desde)
 def mx(ticker):
  name,links=f.bmv_links(page,ticker,args.desde); raw=[]
  if not links: raise ValueError('No se localizaron enlaces del año solicitado')
  for url,published in links:
   rows=f.parse_bmv_bytes(f.get_bytes(url),url,published)
   if not rows: raise ValueError('Reporte sin conceptos compatibles: '+url)
   entities={r['Entidad'].upper() for r in rows if r['Entidad']}
   if entities and entities!={ticker.upper()}: raise ValueError('Entidad inconsistente: '+str(entities))
   raw.extend(rows); time.sleep(.3)
  return examine(name,ticker,'MX',raw,args.desde)
 results=[]
 with cf.ThreadPoolExecutor(max_workers=3) as ex:
  pending={ex.submit(fun,t):(market,t) for market,universe,fun in [('US',US,us),('MX',MX,mx)] for t in universe}
  for fut in cf.as_completed(pending):
   market,ticker=pending[fut]
   try:r=fut.result()
   except Exception as e:r=dict(mercado=market,ticker=ticker,resultado='Error',detalle=str(e))
   results.append(r); print(market,ticker,r['resultado'],r.get('campos_core',''),r.get('detalle',''),flush=True)
   Path(args.salida).write_text(json.dumps(results,ensure_ascii=False,indent=2),encoding='utf-8')
if __name__=='__main__':main()
