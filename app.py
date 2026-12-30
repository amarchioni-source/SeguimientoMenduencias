"""Dashboard de menudencias con contraseña + página /actualizar para el equipo.

Los datos viven en GitHub: el servidor lee de ahí la última versión y ahí guarda cada publicación.
"""
import base64, hashlib, hmac, json, os, re, threading, time, urllib.error, urllib.request
from pathlib import Path
from flask import Flask, Response, jsonify, request, send_file

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024
BASE = Path(__file__).parent
REPO = os.environ.get("GITHUB_REPO", "amarchioni-source/SeguimientoMenduencias")
API = os.environ.get("GITHUB_API", "https://api.github.com")
RAMA = os.environ.get("GITHUB_RAMA", "main")
DATOS = ("index.html", "plan_faena.json", "excluir.json")  # lo que cambia al publicar
MOTOR = {"actualizar.py": "actualizar.py", "prod_hgr.json": "prod_hgr.json", "motor.py": "motor/motor.py",
         "lector.py": "motor/lector.py", "trabajador.js": "motor/trabajador.js"}
RX = {"menud": re.compile(r"const DATA_MENUD = (\{.*?\});\n"), "hgr": re.compile(r"const DATA_HGR = (\{.*?\});\n")}
candado = threading.Lock()
memoria = {"commit": None, "archivos": None, "visto": 0.0}


@app.before_request
def auth():
    clave = os.environ.get("APP_PASSWORD")
    if not clave:
        # sin contraseña configurada solo se puede ver en una PC local
        return None if request.remote_addr == "127.0.0.1" and not os.environ.get("RENDER") else Response("Falta configurar APP_PASSWORD", 503)
    a = request.authorization
    if not (a and hmac.compare_digest((a.password or "").encode(), clave.encode())):
        return Response("Acceso restringido", 401, {"WWW-Authenticate": 'Basic realm="Menudencias"'})


@app.after_request
def sin_cache(r):
    r.headers["Cache-Control"] = "no-store"
    return r


# ------------------------------------------------------------ GitHub
def gh(metodo, ruta, cuerpo=None, crudo=False):
    req = urllib.request.Request(
        f"{API}/repos/{REPO}/{ruta}", method=metodo, data=None if cuerpo is None else json.dumps(cuerpo).encode(),
        headers={"Authorization": "Bearer " + os.environ["GITHUB_TOKEN"].strip(), "Content-Type": "application/json",
                 "Accept": "application/vnd.github.raw+json" if crudo else "application/vnd.github+json",
                 "User-Agent": "dashboard-stock"})
    with urllib.request.urlopen(req, timeout=40) as r:
        return r.read().decode("utf8") if crudo else json.load(r)


def leer_local():
    return {n: (BASE / n).read_text(encoding="utf8") for n in DATOS}


def ultima_version(forzar=False):
    """(commit, archivos) de lo último guardado en GitHub; si no se puede leer, lo último que se conoce."""
    if not os.environ.get("GITHUB_TOKEN"):
        return None, memoria["archivos"] or leer_local()
    if forzar or not memoria["archivos"] or time.time() - memoria["visto"] > 30:
        try:
            commit = gh("GET", f"git/ref/heads/{RAMA}")["object"]["sha"]
            if commit != memoria["commit"]:
                archivos = {n: gh("GET", f"contents/{n}?ref={commit}", crudo=True) for n in DATOS}
                memoria.update(commit=commit, archivos=archivos)
            memoria["visto"] = time.time()
        except (OSError, ValueError, KeyError) as e:
            if forzar:
                raise
            app.logger.error("No se pudo leer GitHub: %s", e)
    return memoria["commit"], memoria["archivos"] or leer_local()


def huella(archivos):
    return hashlib.sha256("\0".join(archivos[n] for n in DATOS).encode()).hexdigest()


def guardar_en_github(base, archivos, mensaje):
    """Un solo commit con todos los archivos: o quedan todos, o ninguno."""
    arbol = gh("GET", f"git/commits/{base}")["tree"]["sha"]
    hojas = [{"path": n, "mode": "100644", "type": "blob",
              "sha": gh("POST", "git/blobs", {"content": base64.b64encode(t.encode()).decode(), "encoding": "base64"})["sha"]}
             for n, t in archivos.items()]
    nuevo = gh("POST", "git/trees", {"base_tree": arbol, "tree": hojas})["sha"]
    commit = gh("POST", "git/commits", {"message": mensaje, "tree": nuevo, "parents": [base]})["sha"]
    gh("PATCH", f"git/refs/heads/{RAMA}", {"sha": commit, "force": False})
    return commit


# ------------------------------------------------------------ páginas
@app.route("/")
def dashboard():
    return Response(ultima_version()[1]["index.html"], mimetype="text/html")


@app.route("/actualizar")
def actualizar():
    return send_file(BASE / "web" / "actualizar.html", mimetype="text/html")


@app.route("/motor/<nombre>")
def motor(nombre):
    if nombre not in MOTOR:
        return Response("No existe", 404)
    return send_file(BASE / MOTOR[nombre], mimetype="text/javascript" if nombre.endswith(".js") else "text/plain")


@app.route("/estado")
def estado():
    archivos = ultima_version()[1]
    return jsonify(archivos=archivos, huella=huella(archivos), puedePublicar=bool(os.environ.get("GITHUB_TOKEN")))


# ------------------------------------------------------------ publicar
def error(texto, codigo):
    return jsonify(error=texto + " No se publicó nada; sigue la versión anterior."), codigo


def revisar(d):
    """Valida lo que manda el navegador. Solo se aceptan datos: la página en sí no se puede cambiar desde acá."""
    for k in ("menud", "hgr", "plan", "excluir", "huella"):
        if not isinstance(d.get(k), str):
            raise ValueError("faltan datos")
    seg = {}
    for k in ("menud", "hgr"):
        t = d[k]
        if "\n" in t or "</" in t:
            raise ValueError("formato")
        x = seg[k] = json.loads(t)
        if not re.fullmatch(r"\d{4}-\d\d-\d\d", str(x["corte"])) or not all(x[c] and isinstance(x[c], list) for c in ("codigos", "ventas", "semanas")):
            raise ValueError("datos incompletos")
    plan, excluir = json.loads(d["plan"]), json.loads(d["excluir"])
    if not plan or not all(re.fullmatch(r"\d{1,2}", w) and 0 <= p["kosher"] <= p["total"] < 10000 for w, p in plan.items()):
        raise ValueError("faena")
    if set(excluir) != {"ships"} or not all(re.fullmatch(r"\d{3,6}(-\d{1,3})?", n) for n in excluir["ships"]):
        raise ValueError("shipments")
    return seg["menud"]["corte"]


@app.route("/publicar", methods=["POST"])
def publicar():
    if request.headers.get("X-Menudencias") != "1" or not request.is_json:
        return error("Pedido no válido.", 400)
    d = request.get_json(silent=True)
    try:
        corte = revisar(d if isinstance(d, dict) else {})
    except (ValueError, KeyError, TypeError, AttributeError) as e:
        app.logger.error("Publicación rechazada: %r", e)
        return error("Los datos generados no están completos.", 400)
    if not os.environ.get("GITHUB_TOKEN"):
        return error("Falta configurar GITHUB_TOKEN en Render.", 503)
    with candado:
        try:
            base, actual = ultima_version(forzar=True)
            if huella(actual) != d["huella"]:
                return error("Otra persona publicó mientras tanto. Recargá la página y volvé a calcular.", 409)
            html = actual["index.html"]
            for k, var in (("menud", "DATA_MENUD"), ("hgr", "DATA_HGR")):
                html, n = RX[k].subn(lambda _: f"const {var} = {d[k]};\n", html, count=1)
                if n != 1:
                    return error("La página publicada no tiene el formato esperado.", 500)
            nuevos = {"index.html": html, "plan_faena.json": d["plan"], "excluir.json": d["excluir"]}
            if nuevos == actual:
                return error("No hay ningún cambio para publicar.", 400)
            que = "Actualizacion" if d.get("conArchivos") else "Faena y datos manuales, corte"
            commit = guardar_en_github(base, nuevos, f"{que} {corte[8:]}-{corte[5:7]} (desde la pagina)")
        except urllib.error.HTTPError as e:
            app.logger.error("GitHub %s: %s", e.code, e.read()[:300])
            return error("El permiso de GitHub venció o no alcanza." if e.code in (401, 403, 404)
                         else "Otra persona publicó mientras tanto. Recargá la página y volvé a calcular." if e.code in (409, 422)
                         else f"GitHub respondió con error {e.code}.", 502)
        except OSError as e:
            app.logger.error("GitHub: %s", e)
            return jsonify(error="Se cortó la conexión con GitHub. Abrí el dashboard y mirá la fecha antes de repetir."), 502
        memoria.update(commit=commit, archivos=nuevos, visto=time.time())
    return jsonify(ok=True, commit=commit[:7])


if __name__ == "__main__":
    app.run(port=int(os.environ.get("PORT", 5000)))
