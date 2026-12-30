// Corre el motor de Python dentro del navegador: los Excel no salen de esta PC.
const V='https://cdn.jsdelivr.net/pyodide/v0.29.3/full/';
const avisar=m=>postMessage({avance:m});
async function traer(n){const r=await fetch('/motor/'+n);if(!r.ok)throw Error('No se pudo cargar '+n+' ('+r.status+')');return r.text()}
onmessage=async({data:m})=>{let py;
 try{
  avisar('Descargando el motor de cálculo…');
  try{importScripts(V+'pyodide.js');py=await loadPyodide({indexURL:V});if(m.stock)await py.loadPackage(['python-calamine'])}
  catch(e){throw Error('No se pudo descargar el motor de cálculo. Revisá la conexión a internet (tiene que permitir cdn.jsdelivr.net).')}
  py.FS.mkdirTree('/m');
  await Promise.all(['actualizar.py','prod_hgr.json','motor.py','lector.py'].map(async n=>py.FS.writeFile('/m/'+n,await traer(n))));
  for(const n in m.archivos)py.FS.writeFile('/m/'+n,m.archivos[n]);
  for(const k of ['stock','ventas'])if(m[k])py.FS.writeFile('/m/_'+k+'.xlsx',new Uint8Array(m[k]));
  py.globals.set('avance',avisar);
  py.globals.set('PEDIDO',JSON.stringify({fecha:m.fecha,stock:m.stock?'/m/_stock.xlsx':null,ventas:m.ventas?'/m/_ventas.xlsx':null,
   nombres:m.nombres,plan:m.plan,excluir:m.excluir,semanas:m.semanas}));
  const out=await py.runPythonAsync(`
import sys, json, traceback, types
sys.path.insert(0,'/m')
P = json.loads(PEDIDO)
if not P['stock']:  # sin archivos no hace falta el lector de Excel
    sys.modules['python_calamine'] = types.SimpleNamespace(CalamineWorkbook=None)
import motor
try:
    sal = motor.calcular(avisar=avance, **P)
except motor.Problema as e:
    sal = dict(error=str(e))
except Exception as e:
    traceback.print_exc()
    sal = dict(error='El cálculo falló y no se publicó nada. Puede ser un archivo con otro formato. Detalle: '+traceback.format_exc().strip().splitlines()[-1])
json.dumps(sal,ensure_ascii=False,default=float)`);
  postMessage(JSON.parse(out));
 }catch(e){postMessage({error:e.message||String(e)})}
};
