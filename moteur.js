// Le moteur du simulateur, le même fichier Python que la version à installer, exécuté ici par Pyodide.
import {loadPyodide} from './pyodide/pyodide.mjs';
const TOTAL = 12447300, F = self.fetch.bind(self); let lu = 0, dit = 0;
const avance = (a, etape) => postMessage({avance: a, etape});
self.fetch = async (u, o) => { const r = await F(u, o); if (!r.body || !r.ok) return r; return new Response(r.body.pipeThrough(new TransformStream({transform(x, k) { lu += x.length; const h = Date.now(); if (h - dit > 90) { dit = h; avance(Math.min(.99, lu / TOTAL), 'Téléchargement du moteur'); } k.enqueue(x); }})), {status: r.status, headers: r.headers}); };
self.versPage = t => postMessage({suivi: t}); self.versPort = (k, d) => { const x = d.toJs(); d.destroy(); postMessage({ecrire: k, d: x}, [x.buffer]); }; self.fermerPort = k => postMessage({fermer: k}); self.moteurMort = t => postMessage({mort: t});
const PONT = `
import sys, json, asyncio, queue, time, js, traceback
from pyodide.ffi import to_js, create_proxy
sys.path.insert(0, '/home/pyodide')
import simu_nectar as M

async def _ici(f, *a, **k): return f(*a, **k)
asyncio.to_thread = _ici                      # pas de fils d'exécution dans le navigateur

class PortWeb:
    """Même usage que PortSerie, mais c'est la page qui tient le port."""
    tous = {}
    def __init__(self, nom, bauds=115200): self.nom = self.chemin = nom; self.entree = queue.Queue(); self.tx = self.rx = self.jetes = 0; self.erreur = ''; self.vif = True; self.tous[nom] = self
    def envoyer(self, d): self.tx += len(d); js.versPort(self.nom, create_proxy(d))
    def fermer(self): self.vif = False; self.tous.pop(self.nom, None); js.fermerPort(self.nom)

M.PortSerie = PortWeb; M.ports_serie = lambda: []

class Page:
    def envoyer(self, d, texte=True): js.versPage(d.decode()); return True

depart = 'Bi-étage et CanSat'
app = M.Application(M.Simulation(M.vol_exemple(), M.Mission(M.exemple(depart)), {}), 0, False); app.neuf, app.modele = True, depart

async def boucle():
    try: await app.tourner()
    except Exception as e: traceback.print_exc(); js.moteurMort(str(e))
tache = asyncio.ensure_future(boucle())

async def appeler(m, u, c):
    try: genre, d, nom = await app.api(m, u, c.to_bytes() if hasattr(c, 'to_bytes') and not isinstance(c, str) else (c or '').encode())
    except M.Erreur as e: return json.dumps({'erreur': str(e)}), None
    except Exception as e: traceback.print_exc(); return json.dumps({'erreur': f'Erreur du moteur : {e}'}), None
    return json.dumps({'genre': genre, 'nom': nom}), d.decode() if isinstance(d, (bytes, bytearray)) and not genre.startswith('application/octet') else to_js(bytes(d))

def suivre(): app.pages[Page()] = (-1, -1)
def recu(k, d): p = PortWeb.tous.get(k); p and (setattr(p, 'rx', p.rx + d.byteLength), p.entree.put(d.to_bytes()))
def jete(k): p = PortWeb.tous.get(k); p and setattr(p, 'jetes', p.jetes + 1)
def coupe(k, t): p = PortWeb.tous.get(k); p and (setattr(p, 'erreur', t), setattr(p, 'vif', False))
`;
const pret = (async () => {
  avance(0, 'Téléchargement du moteur'); const [py, src] = await Promise.all([loadPyodide({indexURL: new URL('./pyodide/', import.meta.url).href}), fetch(new URL('./simu_nectar.py', import.meta.url)).then(r => { if (!r.ok) throw Error('simu_nectar.py manque à côté de la page.'); return r.text(); })]);
  avance(1, 'Calcul du premier vol'); py.FS.writeFile('/home/pyodide/simu_nectar.py', src); await py.runPythonAsync(PONT); self.fetch = F; const g = k => py.globals.get(k); return {appeler: g('appeler'), suivre: g('suivre'), recu: g('recu'), jete: g('jete'), coupe: g('coupe')};
})(); pret.catch(e => avance(null, String(e.message || e).split('\n').filter(Boolean).pop()));
onmessage = async ({data: d}) => {
  const M = await pret; if (d.suivre) return M.suivre(); if (d.port) return d.mort ? M.coupe(d.port, d.mort) : d.jete ? M.jete(d.port) : M.recu(d.port, d.d);
  try { const r = await M.appeler(d.m, d.u, d.c ?? ''), [t, corps] = [r.get(0), r.get(1)]; r.destroy(); postMessage({id: d.id, ...JSON.parse(t), corps}); } catch (e) { postMessage({id: d.id, erreur: String(e.message || e).split('\n').filter(Boolean).pop()}); }
};
